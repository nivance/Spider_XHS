import os
import time
import random
import hashlib
import binascii
from pathlib import Path

from loguru import logger
from dotenv import load_dotenv

_A1_CHARSET = 'abcdefghijklmnopqrstuvwxyz1234567890'
_PROJECT_ROOT = Path(__file__).resolve().parent.parent


def load_env():
    env_path = _PROJECT_ROOT / '.env'
    if not env_path.is_file():
        env_path = _PROJECT_ROOT / 'env'
    if env_path.is_file():
        load_dotenv(env_path)
    cookies_str = os.getenv('COOKIES')
    return cookies_str


def init():
    cookies_str = load_env()
    output_dir = Path(os.getenv('OUTPUT_DIR', '').strip() or 'datas').expanduser()
    output_dir = (_PROJECT_ROOT / output_dir).resolve()
    media_base_path = output_dir / 'media_datas'
    excel_base_path = output_dir / 'excel_datas'
    for path in (media_base_path, excel_base_path):
        if not path.is_dir():
            path.mkdir(parents=True, exist_ok=True)
            logger.info(f'创建目录 {path}')
    base_path = {
        'media': str(media_base_path),
        'excel': str(excel_base_path),
    }
    return cookies_str, base_path


def generate_a1():
    ts_hex = hex(int(time.time() * 1000))[2:]
    random_str = ''.join(random.choices(_A1_CHARSET, k=30))
    a_part = ts_hex + random_str + '5' + '0' + '000'
    crc = binascii.crc32(a_part.encode()) & 0xFFFFFFFF
    return (a_part + str(crc))[:52]


def generate_web_id(a1):
    return hashlib.md5(a1.encode()).hexdigest()
