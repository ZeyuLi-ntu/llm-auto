"""Small local-only response-format probe; never a rate-extraction approval."""
from __future__ import annotations

import argparse
import json
import time
from pathlib import Path

from market_rates.common import load, save
from market_rates.ollama_adapter import check_model, request_json, runtime_status, settings


def probe_reply(config, *, structured=True):
    chosen = settings(config)
    payload = {"model": chosen["text_model"], "stream": False, "think": False,
               "messages": [{"role": "user", "content": 'Return exactly this JSON object: {"ok": true}'}],
               "options": {"temperature": 0, "num_ctx": chosen["num_ctx"], "num_predict": 128}, "keep_alive": "5m"}
    if structured:
        payload["format"] = {"type": "object", "properties": {"ok": {"type": "boolean"}},
                             "required": ["ok"], "additionalProperties": False}
    return request_json(config, "/api/chat", payload, timeout=chosen["timeout_seconds"])


def check_structured_reply(config):
    started = time.monotonic()
    chosen = settings(config)
    version = request_json(config, "/api/version").get("version", "未知")
    expected = [
        ["Minimum deposit", "3 months", "6 months"],
        ["S$10,000", "2.04%", "-"],
        ["S$50,000", "2.12%", "2.18%"],
        ["S$100,000", "-", "2.22%"],
    ]
    message = "Copy every cell into rows, including the header and dashes. Keep all cells as strings.\n"
    message += "\n".join(" | ".join(row) for row in expected)
    schema = {"type": "object", "properties": {"rows": {"type": "array", "items": {
        "type": "array", "items": {"type": "string"}}}}, "required": ["rows"], "additionalProperties": False}
    payload = dict(model=chosen["text_model"], stream=False, think=chosen["think"],
                   messages=[dict(role="user", content=message)], format=schema,
                   options=dict(temperature=0, num_ctx=chosen["num_ctx"], num_predict=chosen["num_predict"]),
                   keep_alive=chosen["keep_alive"])
    raw = request_json(config, "/api/chat", payload, timeout=chosen["timeout_seconds"])
    content = raw.get("message", {}).get("content", "")
    try:
        value = json.loads(content)
    except (TypeError, ValueError):
        value = None
    if value != {"rows": expected}:
        raise ValueError(f"Ollama {version} 上的 {chosen['text_model']} 未按原样返回测试表格。请检查 Ollama 版本、模型或上下文设置。")
    return dict(version=version, elapsed_seconds=round(time.monotonic()-started, 2), loaded=runtime_status(config))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--config", default="config/project.local.json")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    folder = Path(args.out)
    folder.mkdir(parents=True, exist_ok=False)
    config = load(args.config)
    chosen = settings(config)
    check_model(config, chosen["text_model"])
    for name in ("plain", "schema"):
        started = time.monotonic()
        try:
            raw = probe_reply(config, structured=name=="schema")
            save(folder / f"{name}-raw.json", raw)
            status = {"content": raw.get("message", {}).get("content"),
                      "done_reason": raw.get("done_reason"),
                      "thinking_present": bool(raw.get("message", {}).get("thinking")),
                      "input_tokens": raw.get("prompt_eval_count"), "output_tokens": raw.get("eval_count")}
        except Exception as exc:
            status = {"error": f"{type(exc).__name__}: {exc}"}
        status["elapsed_seconds"] = round(time.monotonic() - started, 2)
        save(folder / f"{name}-status.json", status)
        print(name, status, flush=True)
    save(folder / "runtime.json", runtime_status(config))


if __name__ == "__main__":
    main()
