"""主配置文件（config.ini）的读写服务。

统一封装 ConfigParser 的读取与写入，并在写入时使用同目录临时文件 + 原子替换，
避免工作线程在界面保存配置时读到写了一半的文件。
"""

import configparser
import os
import threading

from project_paths import MAIN_CONFIG_PATH


_CONFIG_LOCK = threading.RLock()


def read_main_config():
    """读取主配置；文件不存在时返回空的 ConfigParser。"""
    with _CONFIG_LOCK:
        config = configparser.ConfigParser()
        if os.path.exists(MAIN_CONFIG_PATH):
            config.read(MAIN_CONFIG_PATH, encoding="utf-8")
        return config


def write_main_config(config):
    """原子写入主配置，避免其他线程读取到不完整内容。"""
    tmp_path = MAIN_CONFIG_PATH + ".tmp"
    with _CONFIG_LOCK:
        with open(tmp_path, "w", encoding="utf-8") as f:
            config.write(f)
        os.replace(tmp_path, MAIN_CONFIG_PATH)


def ensure_section(config, section):
    """确保指定配置节存在并返回该节。"""
    if section not in config:
        config[section] = {}
    return config[section]


def get_main_config_value(section, key, default=""):
    """读取单个主配置项。"""
    config = read_main_config()
    if section not in config:
        return default
    return config[section].get(key, default)


def save_main_config_value(section, key, value):
    """更新单个主配置项并以原子方式写回。"""
    with _CONFIG_LOCK:
        config = read_main_config()
        ensure_section(config, section)[key] = str(value)
        write_main_config(config)
