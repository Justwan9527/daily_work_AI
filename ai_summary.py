import requests
import json
import datetime
import traceback

OLLAMA_URL = "http://localhost:11434/api/generate"
MODEL = "qwen2.5:14b"


def log(msg):
    print(f"[AI] {datetime.datetime.now().strftime('%H:%M:%S')} {msg}")


def summarize(subject, body):

    prompt = f"""
请将以下邮件总结为中文工作内容，用于绩效考核：

要求：
- 1-2句
- 简洁专业
- 不要解释过程

邮件主题：{subject}
邮件内容：{body[:2000]}
"""

    payload = {
        "model": MODEL,
        "prompt": prompt,
        "stream": False
    }

    try:
        log("调用AI中...")
        log(f"Subject: {subject}")

        res = requests.post(OLLAMA_URL, json=payload, timeout=120)

        log(f"HTTP: {res.status_code}")

        data = json.loads(res.text)

        result = data.get("response", "").strip()

        log("AI返回结果:")
        print(result)

        return result

    except Exception as e:
        log("❌ AI调用失败")
        log(str(e))
        traceback.print_exc()
        return "AI总结失败"