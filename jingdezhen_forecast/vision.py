# 导读：调用百炼视觉模型识别天气截图，检查请求地址并隐藏敏感信息。
"""用阿里云百炼视觉模型测试天气截图，不在项目中保存 API Key。

调用方提供天气截图。先核对图片如何转成请求内容，再看 extract_weather_forecast_from_image() 如何取出预报字段。识别结果需要交给预测流程校验。
"""

from __future__ import annotations

import argparse
import base64
import csv
import json
import mimetypes
import sys
from pathlib import Path
from urllib.parse import urlparse

import requests


ALLOWED_API_HOST_SUFFIX = ".aliyuncs.com"


# ── 读取配置与解析模型响应，图片编码紧邻实际请求 ──
def load_bailian_csv(path: Path) -> tuple[str, str]:
    """读取百炼导出的键值型 CSV，返回 (api_key, openai_base_url)。"""
    values: dict[str, str] = {}
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        for row in csv.reader(handle):
            if len(row) >= 2:
                values[row[0].strip().lower()] = row[1].strip()

    api_key = values.get("apikey", "")
    base_url = values.get("openaicompatible", "")
    if not api_key:
        raise ValueError("CSV 中没有找到 apiKey 字段。")
    if not base_url:
        raise ValueError("CSV 中没有找到 openAiCompatible 字段。")

    api_endpoint_url_parts = urlparse(base_url)
    if api_endpoint_url_parts.scheme != "https" or not api_endpoint_url_parts.hostname:
        raise ValueError("百炼接口必须是有效的 HTTPS 地址。")
    if not (
        api_endpoint_url_parts.hostname == "aliyuncs.com"
        or api_endpoint_url_parts.hostname.endswith(ALLOWED_API_HOST_SUFFIX)
    ):
        raise ValueError("拒绝把 API Key 发送到非 aliyuncs.com 地址。")
    return api_key, base_url.rstrip("/")


# ── 解析 JSON 响应：剥离模型偶尔附带的 Markdown 代码围栏，并解析为字典或列表 ──
def parse_json_response(text: str) -> object:
    """兼容模型偶尔附加 Markdown 代码围栏的情况。"""
    cleaned = text.strip()
    # 模型有时会返回 ```json ... ``` 代码块；先去掉首尾围栏行再交给 json.loads 解析
    if cleaned.startswith("```"):
        lines = cleaned.splitlines()
        if lines and lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        cleaned = "\n".join(lines).strip()
    return json.loads(cleaned)


def build_image_data_url(path: Path) -> str:
    """将本地图片编码成带媒体类型的请求地址。"""
    mime_type = mimetypes.guess_type(path.name)[0] or "image/png"
    image_base64_text = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime_type};base64,{image_base64_text}"


def extract_weather_forecast_from_image(
    *, api_key: str, base_url: str, model: str, image_path: Path, timeout: int
) -> tuple[object, dict]:
    """提交天气截图给视觉模型并解析结构化预报。"""
    prompt = """你是气象数据录入程序。请读取这张 Weather.com 景德镇天气预报截图。
只输出一个 JSON 对象，不要输出 Markdown 或解释文字。结构如下：
{
  "location": "页面显示的地点",
  "page_observation_time": "页面显示的更新时间；看不清则为 null",
  "temperature_unit": "C 或 F；必须按截图判断",
  "wind_speed_unit": "km/h、mph 或其他截图单位",
  "forecast": [
    {
      "source_row_number": 1,
      "date_label": "截图中的日期标签",
      "condition": "天气现象",
      "precipitation_probability": 0,
      "low_temperature": 0,
      "high_temperature": 0,
      "wind_speed": 0,
      "wind_direction": "风向"
    }
  ]
}
规则：
1. 数值字段只填数字；看不清的字段填 null；不得猜测截图之外的数据。
2. 必须从截图第一条天气数据横行开始逐行读取，source_row_number 从1连续编号。
3. 每个对象的日期、天气、降水概率、低温、高温、风速和风向必须来自同一条水平横行，严禁把下一行日期贴到上一行数据。
4. Weather.com 第一条通常是“今天”或“今天白天”，这一行不得省略；即使其左侧标签被遮挡或裁切，只要第一行数据存在，也将 date_label 写为“今天”。
5. 后续“周X DD”行按画面顺序逐行录入，不得为了补齐日期而移动其他字段。"""
    payload = {
        "model": model,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {
                        "type": "image_url",
                        "image_url": {"url": build_image_data_url(image_path)},
                    },
                ],
            }
        ],
        "temperature": 0,
        # 完整十日区域通常有15行；1200会在加入逐行审计字段后截断JSON。
        # 这是输出上限，不是固定计费量，实际仍按模型真实输出Token计费。
        "max_tokens": 2400,
        "enable_thinking": False,
        "stream": False,
    }
    response = requests.post(
        f"{base_url}/chat/completions",
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        json=payload,
        timeout=timeout,
        allow_redirects=False,
    )
    if response.status_code != 200:
        # 错误正文通常包含错误码和 request_id；绝不打印请求头或 API Key。
        detail = response.text.replace(api_key, "<redacted>")[:1500]
        raise RuntimeError(f"百炼返回 HTTP {response.status_code}: {detail}")

    vision_api_response = response.json()
    weather_answer_text = vision_api_response["choices"][0]["message"]["content"]
    parsed_weather_answer = parse_json_response(weather_answer_text)
    usage = vision_api_response.get("usage") or {}
    return parsed_weather_answer, usage


def main() -> int:
    """读取图片与配置选项，执行识别并输出结果。"""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="测试百炼视觉模型识别天气截图")
    parser.add_argument("--api-key-csv", required=True, type=Path)
    parser.add_argument("--image", required=True, type=Path)
    parser.add_argument("--model", default="qwen3.5-flash")
    parser.add_argument("--timeout", type=int, default=90)
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("test_fixtures/bailian_weather_debug.json"),
    )
    args = parser.parse_args()

    if not args.api_key_csv.is_file():
        raise FileNotFoundError(f"找不到 API Key CSV：{args.api_key_csv}")
    if not args.image.is_file():
        raise FileNotFoundError(f"找不到截图：{args.image}")

    api_key, base_url = load_bailian_csv(args.api_key_csv)
    result, usage = extract_weather_forecast_from_image(
        api_key=api_key,
        base_url=base_url,
        model=args.model,
        image_path=args.image,
        timeout=args.timeout,
    )

    output = {
        "model": args.model,
        "source_image": args.image.name,
        "usage": usage,
        "result": result,
    }
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(
        json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    print("百炼视觉 API 调用成功。")
    print(f"模型：{args.model}")
    print(f"用量：{json.dumps(usage, ensure_ascii=False)}")
    print(f"结果文件：{args.output.resolve()}")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
