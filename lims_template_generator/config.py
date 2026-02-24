"""配置加载"""
import os
from pathlib import Path

import yaml
from dotenv import load_dotenv

load_dotenv()

CONFIG_PATH = Path(__file__).parent.parent / "config.yaml"


def load_config():
    """加载配置文件"""
    if CONFIG_PATH.exists():
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return yaml.safe_load(f)
    return {}


def get_api_key():
    """获取 API Key"""
    return os.getenv("DASHSCOPE_API_KEY", "")


def get_model():
    """获取模型名称"""
    config = load_config()
    return config.get("bailian", {}).get("model", "qwen3.5-plus")


def get_base_url():
    """获取 API Base URL"""
    config = load_config()
    return config.get("bailian", {}).get("base_url", "https://dashscope.aliyuncs.com/compatible-mode/v1")
