import os
import json
import logging
import re
from dotenv import load_dotenv
from openai import OpenAI

load_dotenv(dotenv_path='.txt')
logging.basicConfig(level=logging.INFO, format='[%(levelname)s] %(message)s')
logger = logging.getLogger("PPT_Engine")


class Config:
    API_KEY = os.getenv("SILICON_API_KEY")
    BASE_URL = os.getenv("SILICON_BASE_URL", "https://api.siliconflow.cn/v1")
    MODEL_NAME = os.getenv("MODEL_NAME", "Qwen/Qwen2.5-72B-Instruct")
    SERPER_KEY = os.getenv("SERPER_API_KEY")

    FILE_EXT = "prompts_extraction.json"
    FILE_GEN = "prompts_generation.json"


class PromptLoader:
    @staticmethod
    def load(filename, key_name, **kwargs):
        if not os.path.exists(filename):
            raise FileNotFoundError(f"Missing prompt file: {filename}")
        with open(filename, "r", encoding="utf-8") as f:
            data = json.load(f)
        content = data[key_name]["content"]
        for k, v in kwargs.items():
            content = content.replace(f"{{{k}}}", str(v))
        return content


class AIUtils:
    @staticmethod
    def safe_json_parse(content: str):
        content = content.strip()
        try:
            return json.loads(content)
        except:
            pass
        try:
            match = re.search(r"```(?:json)?\s*(\{.*\}|\[.*\])\s*```", content, re.DOTALL)
            if match: return json.loads(match.group(1))
        except:
            pass
        try:
            match = re.search(r"(\{[\s\S]*\}|\[[\s\S]*\])", content)
            if match: return json.loads(match.group(1))
        except:
            pass
        return None


client = OpenAI(api_key=Config.API_KEY, base_url=Config.BASE_URL)