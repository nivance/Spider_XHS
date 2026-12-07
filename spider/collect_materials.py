"""Collect selected Xiaohongshu notes from an Excel list of creators."""

import argparse
import json
import os
import re
import sqlite3
import sys
from collections import Counter
from contextlib import closing, contextmanager
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from urllib.parse import urlencode, urlsplit

from loguru import logger
from openpyxl import load_workbook
from requests import HTTPError

from spider.material_store import (
    COUNTS, prepare_database, record_scan, save_selected_note, sync_bloggers, utc_now,
)
from spider.spider import Data_Spider
from xhs_utils.common_util import load_env
from xhs_utils.data_util import download_media, download_note
from xhs_utils.xhs_pc import XHSPcAuth


PROJECT_ROOT = Path(__file__).resolve().parents[1]
PROFILE_PATH = re.compile(r'/user/profile/([a-zA-Z0-9_-]+)')
NOTE_ID = re.compile(r'[a-zA-Z0-9_-]+')
HYPERLINK = re.compile(r'^\s*=\s*HYPERLINK\(\s*"([^"]+)"', re.IGNORECASE)
INTEGER_COUNT = re.compile(r'[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+')
LOGIN_ERROR = re.compile(r'未登录|请.{0,3}登录|登录.{0,3}(?:失效|过期)|unauthenticated|login required|not logged in', re.I)
INVALID_DIRECTORY_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


class SessionExpired(RuntimeError):
    pass


@dataclass(frozen=True)
class Settings:
    workbook: Path
    database: Path
    output: Path
    min_likes: int
    hot_cover_likes_gt: int

    @classmethod
    def from_env(cls):
        paths = ('XHS_BLOGGER_XLSX', 'XHS_MATERIAL_DB', 'OUTPUT_DIR')
        thresholds = ('XHS_MATERIAL_MIN_LIKES', 'XHS_HOT_COVER_LIKES_GT')
        names = paths + thresholds
        values = {name: os.getenv(name, '').strip() for name in names}
        missing = [name for name in names if not values[name]]
        if missing:
            raise ValueError(f'请在 .env 或 env 中配置 {", ".join(missing)}')
        for name in thresholds:
            if not re.fullmatch(r'[0-9]+', values[name]):
                raise ValueError(f'{name} 必须是非负整数')
        workbook, database, output = (
            (PROJECT_ROOT / Path(values[name]).expanduser()).resolve() for name in paths
        )
        min_likes, hot_cover_likes_gt = (int(values[name]) for name in thresholds)
        if hot_cover_likes_gt > 2**63 - 1:
            raise ValueError('XHS_HOT_COVER_LIKES_GT 超出 SQLite 整数范围')
        return cls(workbook, database, output, min_likes, hot_cover_likes_gt)


def read_bloggers(path):
    bloggers = {}
    with closing(load_workbook(path, data_only=False)) as workbook:
        if '关注列表' not in workbook:
            raise ValueError('账号表缺少「关注列表」工作表')
        sheet = workbook['关注列表']
        if tuple(cell.value for cell in sheet[4][1:5]) != ('账号昵称', '关注状态', '主页链接', '个人简介'):
            raise ValueError('「关注列表」第 4 行 B 至 E 列的表头不匹配')
        for row in sheet.iter_rows(min_row=5, max_col=5):
            if not any(cell.value not in (None, '') or cell.hyperlink for cell in row):
                continue
            link = row[3]
            value = (link.hyperlink.target if link.hyperlink else None) or str(link.value or '').strip()
            formula = HYPERLINK.match(value)
            try:
                url = urlsplit(formula[1] if formula else value)
                match = PROFILE_PATH.fullmatch(url.path.rstrip('/')) if url.scheme in ('http', 'https') else None
                if not match or url.netloc.lower() not in ('www.xiaohongshu.com', 'xiaohongshu.com'):
                    raise ValueError
            except ValueError:
                logger.warning('忽略 Excel 第 {} 行的无效主页地址', link.row)
                continue
            user_id = match[1]
            bloggers.setdefault(user_id, {
                'user_id': user_id,
                'profile_url': url._replace(path=url.path.rstrip('/'), fragment='').geturl(),
                'nickname': row[1].value,
                'follow_status': row[2].value,
                'bio': row[4].value,
            })
    return list(bloggers.values())


def parse_count(value):
    number = str(value).strip()
    if len(number) > 25 or not INTEGER_COUNT.fullmatch(number):
        return None
    count = int(number.replace(',', ''))
    return count if count <= 2**63 - 1 else None


def account_label(nickname, user_id):
    return f'{str(nickname or "").strip() or "未命名"}（{user_id}）'


def account_directory(nickname, user_id):
    name = INVALID_DIRECTORY_CHARS.sub('_', str(nickname or '').strip())[:80].rstrip(' .')
    return f'{name or "未命名"}-{user_id}'


def cover_filenames(row):
    if not row['published_at']:
        raise ValueError('缺少笔记发布日期')
    date = datetime.fromisoformat(row['published_at']).strftime('%Y%m%d')
    nickname = INVALID_DIRECTORY_CHARS.sub('_', str(row['nickname'] or '').strip())[:50].rstrip(' .')
    title = INVALID_DIRECTORY_CHARS.sub('_', str(row['title'] or '').strip())[:80].rstrip(' .')
    stem = f'{nickname or "未命名"}_{row["liked_count"]}_{date}_{title or "无标题"}'
    return f'{stem}.jpg', f'{stem}_{row["note_id"]}.jpg'


def safe_error(error):
    message = str(error) or type(error).__name__
    message = re.sub(r'(https?://[^\s?\x27"]+)\?[^\s\x27"]*', r'\1', message)
    message = re.sub(r'(?i)(xsec_token|web_session|cookie)\s*[:=]\s*[^\s,]+', r'\1=<已隐藏>', message)
    return ' '.join(message.split())[:350]


def valid_media(path, note_id):
    try:
        metadata = json.loads((path / 'info.json').read_text(encoding='utf-8'))
        if metadata['note_id'] != note_id or (path / 'detail.txt').stat().st_size == 0:
            return False
        if metadata['note_type'] == '视频':
            files = [path / 'video.mp4']
        elif metadata['note_type'] == '图集':
            files = [path / f'image_{index}.jpg' for index, _ in enumerate(metadata['image_list'])]
        else:
            return False
        return bool(files) and all(file.is_file() and file.stat().st_size > 0 for file in files)
    except (OSError, ValueError, TypeError, KeyError):
        return False


@contextmanager
def single_instance(database):
    database.parent.mkdir(parents=True, exist_ok=True)
    lock_path = database.with_suffix(database.suffix + '.lock')
    with lock_path.open('a+b') as lock:
        lock.seek(0)
        try:
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as error:
            raise RuntimeError('无法取得素材库运行锁，可能已有采集任务在运行') from error
        yield


class MaterialCollector:
    def __init__(self, db, spider, settings):
        self.db = db
        self.spider = spider
        self.api = spider.xhs_apis
        self.settings = settings

    def _request_failed(self, message):
        if LOGIN_ERROR.search(str(message)):
            raise SessionExpired('小红书登录已失效')
        valid, reason, response = self.api.get_user_me()
        if not valid and (
            str((response or {}).get('code')) in ('-100', '401') or LOGIN_ERROR.search(str(reason))
        ):
            raise SessionExpired('小红书登录已失效')
        return RuntimeError(safe_error(message))

    def _detail(self, url, note_id):
        success, message, note = self.spider.spider_note(url)
        if not success:
            raise self._request_failed(message)
        if not isinstance(note, dict) or note.get('note_id') != note_id:
            raise RuntimeError('笔记详情的 ID 不匹配')
        return note

    def _scan(self, blogger):
        user_id = blogger['user_id']
        nickname = str(blogger['nickname'] or '').strip()
        account = account_label(nickname, user_id)
        backfill = blogger['backfill_status'] != 'done'
        mode = '首采' if backfill else '日采'
        fetch = self.api.get_user_all_notes if backfill else self.api.get_user_latest_notes
        stats = Counter()
        error = None
        completed = False
        try:
            success, message, notes = fetch(blogger['profile_url'])
            if not success:
                raise self._request_failed(message)
            if not isinstance(notes, list):
                raise RuntimeError('主页接口返回的笔记列表无效')
            seen = set()
            for item in notes:
                note_id = item.get('note_id') if isinstance(item, dict) else None
                if not isinstance(note_id, str) or not NOTE_ID.fullmatch(note_id):
                    logger.warning('博主 {} 的列表中有无效笔记 ID', account)
                    continue
                if note_id in seen:
                    continue
                seen.add(note_id)
                stats['发现'] += 1
                interaction = item.get('interact_info')
                likes = parse_count(interaction.get('liked_count')) if isinstance(interaction, dict) else None
                if likes is None:
                    logger.warning('博主 {} 的笔记 {} 列表点赞数缺失或无效，跳过', account, note_id)
                    continue
                if likes < self.settings.min_likes:
                    continue
                stats['入选'] += 1
                public_url = f'https://www.xiaohongshu.com/explore/{note_id}'
                query = urlencode({'xsec_token': item.get('xsec_token') or '', 'xsec_source': 'pc_user'})
                request_url = f'{public_url}?{query}'
                try:
                    note = self._detail(request_url, note_id)
                    published = note.get('upload_time')
                    if published:
                        note['upload_time'] = datetime.fromisoformat(published).astimezone().isoformat(timespec='seconds')
                except SessionExpired:
                    raise
                except (RuntimeError, ValueError) as problem:
                    stats['失败'] += 1
                    error = f'笔记 {note_id} 详情失败：{safe_error(problem)}'
                    logger.warning('博主 {} {}', account, error)
                    continue
                stats['详情'] += 1
                note.update(note_url=public_url, user_id=user_id, liked_count=likes)
                note['nickname'] = nickname or str(note.get('nickname') or '').strip()
                for field in ('comment_count', 'collected_count'):
                    note[field] = parse_count(note.get(field))
                previous = save_selected_note(self.db, note, request_url)
                stats['新增' if previous is None else '已有'] += 1
                if previous is not None:
                    changes = []
                    for field, label in COUNTS.items():
                        old, new = previous[field], note[field]
                        if new is not None and old != new:
                            change = f' ({new - old:+d})' if old is not None else ''
                            changes.append(f'{label} {old if old is not None else "未知"} → {new}{change}')
                    if changes:
                        logger.info('博主 {} 的笔记 {} {}', account, note_id, '，'.join(changes))
            completed = True
        except RuntimeError as problem:
            stats['失败'] += 1
            error = safe_error(problem)
            logger.warning('博主 {} {}失败：{}', account, mode, error)
            if isinstance(problem, SessionExpired):
                raise
        finally:
            if completed or error:
                record_scan(self.db, user_id, backfill, error)
            summary = '，'.join(f'{key} {stats[key]}' for key in ('发现', '详情', '入选', '新增', '已有', '失败'))
            logger.info('博主 {} {}：{}', account, mode, summary)
        return error is None

    def _download(self, row, root):
        note = json.loads(row['note_snapshot_json'])
        note_id = row['note_id']
        nickname = row['nickname'] or note.get('nickname')
        target = root / account_directory(nickname, row['user_id']) / note_id
        if valid_media(target, note_id):
            return target
        if note['note_type'] == '视频' and not note.get('video_addr'):
            self._refresh_download_snapshot(row, note)
            raise RuntimeError('视频地址缺失，已刷新详情，下轮重试')
        if note['note_type'] == '图集' and not note.get('image_list'):
            self._refresh_download_snapshot(row, note)
            raise RuntimeError('图文地址缺失，已刷新详情，下轮重试')
        staging = root / '.staging'
        staging.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(prefix=f'{note_id}-', dir=staging) as temporary:
            try:
                payload = {**note, 'video_cover': None} if note['note_type'] == '视频' else note
                saved = Path(download_note(payload, temporary, 'media'))
            except HTTPError as problem:
                if problem.response is not None and problem.response.status_code in (401, 403, 404, 410):
                    self._refresh_download_snapshot(row, note)
                raise
            if not valid_media(saved, note_id):
                raise RuntimeError('媒体文件缺失或为空')
            if note['note_type'] == '视频' and note.get('video_cover'):
                try:
                    download_media(saved, 'cover', note['video_cover'], 'image')
                except Exception as problem:
                    (saved / 'cover.jpg').unlink(missing_ok=True)
                    logger.warning('博主 {} 的笔记 {} 封面下载失败：{}',
                                   account_label(nickname, row['user_id']), note_id, safe_error(problem))
                # 保留详情中的封面地址，便于素材记录回溯。
                (saved / 'info.json').write_text(json.dumps(note, ensure_ascii=False) + '\n', encoding='utf-8')
            target.parent.mkdir(parents=True, exist_ok=True)
            if target.exists():
                target.replace(Path(temporary) / 'previous')
            saved.replace(target)
        return target

    def _refresh_download_snapshot(self, row, note):
        refreshed = self._detail(row['request_url'], row['note_id'])
        for field in ('image_list', 'video_addr', 'video_cover'):
            note[field] = refreshed[field]
        with self.db:
            self.db.execute('UPDATE notes SET note_snapshot_json = ? WHERE note_id = ?',
                            (json.dumps(note, ensure_ascii=False), row['note_id']))

    def _download_pending(self):
        root = self.settings.output / 'account'
        rows = self.db.execute("""
            SELECT * FROM notes WHERE download_status IN ('pending', 'failed')
            ORDER BY first_selected_at, note_id
        """).fetchall()
        stats = Counter()
        for row in rows:
            note_id = row['note_id']
            try:
                target = self._download(row, root)
            except (SessionExpired, sqlite3.Error):
                raise
            except Exception as problem:
                error = safe_error(problem)
                with self.db:
                    self.db.execute("UPDATE notes SET download_status = 'failed', download_error = ? WHERE note_id = ?",
                                    (error, note_id))
                stats['失败'] += 1
                logger.warning('博主 {} 的笔记 {} 下载失败：{}',
                               account_label(row['nickname'], row['user_id']), note_id, error)
            else:
                with self.db:
                    self.db.execute("""
                        UPDATE notes SET download_status = 'done', media_path = ?,
                            downloaded_at = ?, download_error = NULL WHERE note_id = ?
                    """, (target.relative_to(self.settings.output).as_posix(), utc_now(), note_id))
                stats['成功'] += 1
        remaining = self.db.execute("SELECT COUNT(*) FROM notes WHERE download_status <> 'done'").fetchone()[0]
        logger.info('媒体下载：成功 {}，失败 {}，待重试 {}', stats['成功'], stats['失败'], remaining)
        return not remaining

    def _archive_hot_covers(self):
        pack = self.settings.output / '爆款封面素材包'
        rows = self.db.execute("""
            SELECT notes.note_id, notes.user_id, notes.nickname, notes.note_type, notes.media_path,
                   notes.note_snapshot_json, notes.title, notes.published_at, notes.liked_count, hot_covers.filename
            FROM notes LEFT JOIN hot_covers ON hot_covers.note_id = notes.note_id
            WHERE download_status = 'done' AND liked_count > ? AND media_path IS NOT NULL
            ORDER BY notes.note_id
        """, (self.settings.hot_cover_likes_gt,))
        stats = Counter()
        for row in rows:
            note_id = row['note_id']
            try:
                filename = row['filename'] or self._reserve_cover_filename(row, pack)
                destination = pack / filename
                if destination.is_file() and destination.stat().st_size > 0:
                    continue
                self._archive_cover(row, destination)
            except (OSError, KeyError, TypeError, ValueError) as problem:
                stats['失败'] += 1
                logger.warning('博主 {} 的笔记 {} 封面归档失败：{}',
                               account_label(row['nickname'], row['user_id']), note_id, safe_error(problem))
            else:
                stats['成功'] += 1
        if stats:
            logger.info('爆款封面归档：成功 {}，失败 {}', stats['成功'], stats['失败'])

    def _reserve_cover_filename(self, row, pack):
        note_id = row['note_id']
        for filename in cover_filenames(row):
            registered = self.db.execute('SELECT 1 FROM hot_covers WHERE filename = ?', (filename,)).fetchone()
            if not registered and not (pack / filename).exists():
                with self.db:
                    self.db.execute('INSERT INTO hot_covers (note_id, filename) VALUES (?, ?)', (note_id, filename))
                return filename
        raise ValueError('素材包中已有同名封面')

    def _archive_cover(self, row, destination):
        legacy = destination.parent / f"{row['note_id']}.jpg"
        if legacy.is_file() and legacy.stat().st_size > 0:
            legacy.replace(destination)
            return
        video = row['note_type'] == '视频'
        source = self.settings.output / row['media_path'] / ('cover.jpg' if video else 'image_0.jpg')
        local_cover = source.is_file() and source.stat().st_size > 0
        destination.parent.mkdir(parents=True, exist_ok=True)
        if video and local_cover:
            source.replace(destination)
            return

        with TemporaryDirectory(dir=destination.parent) as temporary:
            staged = Path(temporary) / 'cover.jpg'
            if local_cover:
                copyfile(source, staged)
            else:
                note = json.loads(row['note_snapshot_json'])
                images = note.get('image_list') or []
                url = note.get('video_cover') if video else next(iter(images), None)
                if not url:
                    raise ValueError('缺少封面图片或下载地址')
                download_media(staged.parent, 'cover', url, 'image')
            if not staged.is_file() or staged.stat().st_size == 0:
                raise ValueError('封面文件缺失或为空')
            staged.replace(destination)

    def run(self, bloggers):
        sync_bloggers(self.db, bloggers)
        accounts = self.db.execute("""
            SELECT * FROM bloggers ORDER BY backfill_status = 'done', user_id
        """).fetchall()
        scan_failed = sum(not self._scan(account) for account in accounts)
        downloaded = self._download_pending()
        self._archive_hot_covers()
        logger.info('账号采集：处理 {}，失败 {}', len(accounts), scan_failed)
        return scan_failed == 0 and downloaded


def main(argv=None):
    parser = argparse.ArgumentParser(description='从 Excel 博主清单采集小红书素材')
    parser.parse_args(argv)
    logger.remove()
    logger.add(sys.stderr, filter=lambda record: record['name'] == __name__, diagnose=False, backtrace=False)
    try:
        cookies = load_env()
        settings = Settings.from_env()
        logger.info('最低点赞 {}，爆款封面点赞需超过 {}，账号表 {}，数据库 {}，素材目录 {}',
                    settings.min_likes, settings.hot_cover_likes_gt, settings.workbook,
                    settings.database, settings.output / 'account')
        bloggers = read_bloggers(settings.workbook)
        if not cookies:
            raise ValueError('请先在 .env 或 env 中配置 COOKIES')
        with single_instance(settings.database), closing(sqlite3.connect(settings.database)) as db:
            prepare_database(db)
            try:
                auth = XHSPcAuth.from_cookie(cookies)
            except (RuntimeError, ValueError) as problem:
                raise RuntimeError(f'登录校验失败：{safe_error(problem)}') from None
            with closing(auth):
                return 0 if MaterialCollector(db, Data_Spider(auth), settings).run(bloggers) else 1
    except (OSError, RuntimeError, ValueError, sqlite3.Error) as problem:
        logger.error('采集任务结束：{}', safe_error(problem))
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
