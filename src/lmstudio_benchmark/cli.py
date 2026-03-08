from __future__ import annotations

import argparse
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import httpx
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT_DIR = Path(__file__).resolve().parents[2]
DEFAULT_DATASET = ROOT_DIR / "datasets" / "linux_do_rules_v2601141640.json"
DEFAULT_BASE_URL = "http://127.0.0.1:1234"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="lmstudio-benchmark",
        description="Run translation benchmarks against LM Studio's local OpenAI-compatible API.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    models_parser = subparsers.add_parser("models", help="List models exposed by the LM Studio server.")
    models_parser.add_argument("--base-url", default=DEFAULT_BASE_URL, help="LM Studio server URL.")
    models_parser.add_argument("--timeout", type=float, default=60.0, help="Request timeout in seconds.")
    models_parser.set_defaults(handler=handle_models)

    run_parser = subparsers.add_parser("run", help="Run the dataset against a selected model.")
    run_parser.add_argument("--base-url", default=DEFAULT_BASE_URL, help="LM Studio server URL.")
    run_parser.add_argument("--timeout", type=float, default=600.0, help="Request timeout in seconds.")
    run_parser.add_argument("--dataset", type=Path, default=DEFAULT_DATASET, help="Path to dataset JSON.")
    run_parser.add_argument("--output-dir", type=Path, default=ROOT_DIR / "runs", help="Directory for run artifacts.")
    run_parser.add_argument("--model", help="Model id. If omitted, the CLI will prompt for selection.")
    run_parser.add_argument(
        "--reference-model",
        help="Optional model id used to generate a reference translation shown beside the benchmark output.",
    )
    run_parser.add_argument("--target-language", default="English", help="Target translation language.")
    run_parser.add_argument("--temperature", type=float, default=0.2, help="Sampling temperature.")
    run_parser.add_argument(
        "--reference-temperature",
        type=float,
        default=0.0,
        help="Sampling temperature for the optional reference model.",
    )
    run_parser.add_argument("--max-tokens", type=int, help="Optional completion token cap.")
    run_parser.add_argument(
        "--max-chars",
        type=int,
        default=1200,
        help="Maximum characters per uploaded segment. Larger items are split automatically.",
    )
    run_parser.add_argument("--limit", type=int, help="Only process the first N segments after splitting.")
    run_parser.add_argument(
        "--segment-id",
        action="append",
        dest="segment_ids",
        help="Only process the specified segment id. Can be passed multiple times.",
    )
    run_parser.add_argument(
        "--extra-instruction",
        default="",
        help="Extra instruction appended to the translation system prompt.",
    )
    run_parser.add_argument(
        "--fail-fast",
        action="store_true",
        help="Stop immediately on the first failed request.",
    )
    run_parser.set_defaults(handler=handle_run)

    report_parser = subparsers.add_parser(
        "report",
        help="Combine previously completed runs into one comparison Excel workbook.",
    )
    report_parser.add_argument(
        "--runs-dir",
        type=Path,
        default=ROOT_DIR / "runs",
        help="Directory containing prior run folders.",
    )
    report_parser.add_argument(
        "--output-dir",
        type=Path,
        default=ROOT_DIR / "reports",
        help="Directory for combined report workbooks.",
    )
    report_parser.add_argument(
        "--dataset-id",
        help="Dataset id to aggregate. Defaults to the id of the default dataset file.",
    )
    report_parser.add_argument(
        "--target-language",
        default="English",
        help="Only include runs for this target language.",
    )
    report_parser.add_argument(
        "--model",
        action="append",
        dest="models",
        help="Only include these model ids. Can be passed multiple times.",
    )
    report_parser.add_argument(
        "--output",
        type=Path,
        help="Optional explicit output .xlsx path.",
    )
    report_parser.set_defaults(handler=handle_report)

    sanitize_parser = subparsers.add_parser(
        "sanitize",
        help="Remove reasoning/thinking tag content from existing run outputs and rebuild their artifacts.",
    )
    sanitize_parser.add_argument(
        "--runs-dir",
        type=Path,
        default=ROOT_DIR / "runs",
        help="Directory containing prior run folders.",
    )
    sanitize_parser.add_argument(
        "--run-dir",
        action="append",
        dest="run_dirs",
        type=Path,
        help="Specific run directory to sanitize. Can be passed multiple times.",
    )
    sanitize_parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Only report which runs would be updated.",
    )
    sanitize_parser.set_defaults(handler=handle_sanitize)

    return parser


def normalize_base_url(base_url: str) -> str:
    stripped = base_url.rstrip("/")
    if stripped.endswith("/v1"):
        return f"{stripped}/"
    return f"{stripped}/v1/"


def make_client(base_url: str, timeout: float) -> httpx.Client:
    return httpx.Client(
        base_url=normalize_base_url(base_url),
        timeout=httpx.Timeout(timeout=timeout, connect=10.0),
        headers={"Content-Type": "application/json"},
    )


def list_models(client: httpx.Client) -> list[dict[str, Any]]:
    response = client.get("models")
    response.raise_for_status()
    payload = response.json()
    models = payload.get("data", [])
    if not isinstance(models, list):
        raise ValueError("Invalid /v1/models response: `data` is not a list.")
    return sorted(
        (model for model in models if isinstance(model, dict) and model.get("id")),
        key=lambda item: str(item.get("id")),
    )


def handle_models(args: argparse.Namespace) -> int:
    with make_client(args.base_url, args.timeout) as client:
        models = list_models(client)

    if not models:
        print("LM Studio did not return any models.", file=sys.stderr)
        return 1

    for index, model in enumerate(models, start=1):
        model_id = model.get("id", "")
        owned_by = model.get("owned_by", "")
        print(f"{index:>2}. {model_id}  {owned_by}".rstrip())

    return 0


def load_dataset(path: Path) -> dict[str, Any]:
    data = json.loads(path.read_text(encoding="utf-8"))
    segments = data.get("segments")
    if not isinstance(segments, list) or not segments:
        raise ValueError(f"Dataset {path} does not contain a non-empty `segments` list.")

    normalized_segments: list[dict[str, Any]] = []
    for raw_segment in segments:
        if not isinstance(raw_segment, dict):
            raise ValueError("Each dataset segment must be an object.")

        segment_id = str(raw_segment.get("id", "")).strip()
        title = str(raw_segment.get("title", "")).strip()
        if not segment_id or not title:
            raise ValueError("Every segment must contain non-empty `id` and `title`.")

        text = raw_segment.get("text")
        lines = raw_segment.get("lines")
        if text is None and isinstance(lines, list):
            text = "\n".join("" if line is None else str(line) for line in lines)
        if not isinstance(text, str) or not text.strip():
            raise ValueError(f"Segment {segment_id} does not contain usable text.")

        normalized = dict(raw_segment)
        normalized["id"] = segment_id
        normalized["title"] = title
        normalized["text"] = text.strip()
        normalized["input_chars"] = len(normalized["text"])
        normalized_segments.append(normalized)

    data["segments"] = normalized_segments
    return data


def split_segment(segment: dict[str, Any], max_chars: int) -> list[dict[str, Any]]:
    text = segment["text"]
    if len(text) <= max_chars:
        return [segment]

    paragraphs = text.split("\n")
    parts: list[dict[str, Any]] = []
    buffer: list[str] = []
    current_length = 0
    part_index = 1

    for paragraph in paragraphs:
        candidate_length = current_length + len(paragraph) + (1 if buffer else 0)
        if buffer and candidate_length > max_chars:
            part_text = "\n".join(buffer).strip()
            part = dict(segment)
            part["id"] = f"{segment['id']}_part{part_index:02d}"
            part["title"] = f"{segment['title']}（第{part_index}段）"
            part["text"] = part_text
            part["input_chars"] = len(part_text)
            parts.append(part)
            buffer = [paragraph]
            current_length = len(paragraph)
            part_index += 1
        else:
            buffer.append(paragraph)
            current_length = candidate_length

    if buffer:
        part_text = "\n".join(buffer).strip()
        part = dict(segment)
        part["id"] = f"{segment['id']}_part{part_index:02d}" if parts else segment["id"]
        part["title"] = f"{segment['title']}（第{part_index}段）" if parts else segment["title"]
        part["text"] = part_text
        part["input_chars"] = len(part_text)
        parts.append(part)

    return parts


def filter_segments(segments: list[dict[str, Any]], segment_ids: list[str] | None, limit: int | None) -> list[dict[str, Any]]:
    filtered = segments
    if segment_ids:
        allowed = {segment_id.strip() for segment_id in segment_ids if segment_id.strip()}
        filtered = [
            segment
            for segment in filtered
            if segment["id"] in allowed or any(segment["id"].startswith(f"{base_id}_part") for base_id in allowed)
        ]
    if limit is not None:
        filtered = filtered[:limit]
    return filtered


def choose_model(models: list[dict[str, Any]]) -> str:
    if not models:
        raise ValueError("No models available to choose from.")

    if not sys.stdin.isatty():
        return str(models[0]["id"])

    print("Available models:")
    for index, model in enumerate(models, start=1):
        model_id = model.get("id", "")
        owned_by = model.get("owned_by", "")
        print(f"{index:>2}. {model_id}  {owned_by}".rstrip())

    while True:
        selection = input("Select a model number: ").strip()
        if not selection.isdigit():
            print("Please input a numeric index.", file=sys.stderr)
            continue
        chosen_index = int(selection)
        if 1 <= chosen_index <= len(models):
            return str(models[chosen_index - 1]["id"])
        print("Selection out of range.", file=sys.stderr)


def build_messages(segment: dict[str, Any], target_language: str, extra_instruction: str) -> list[dict[str, str]]:
    system_lines = [
        "You are a careful translator and benchmark assistant.",
        f"Translate the provided Chinese text into {target_language}.",
        "The user message contains only source text to translate and no metadata.",
        "Keep headings, labels, lists, usernames, domain names, and product names intact where appropriate.",
        "Preserve structure and line breaks as much as possible.",
        "Do not summarize, omit, explain, or add commentary.",
        "Return only the translated text.",
    ]
    if extra_instruction.strip():
        system_lines.append(f"Additional requirement: {extra_instruction.strip()}")

    user_content = build_translation_input(segment)

    return [
        {"role": "system", "content": "\n".join(system_lines)},
        {"role": "user", "content": user_content},
    ]


def build_translation_input(segment: dict[str, Any]) -> str:
    title = str(segment.get("title", "")).strip()
    text = str(segment.get("text", "")).strip()
    parts = [part for part in [title, text] if part]
    if not parts:
        raise ValueError(f"Segment {segment.get('id', '<unknown>')} does not contain translatable text.")
    return "\n\n".join(parts)


def request_translation(
    client: httpx.Client,
    model: str,
    messages: list[dict[str, str]],
    temperature: float,
    max_tokens: int | None,
) -> tuple[dict[str, Any], float]:
    payload: dict[str, Any] = {
        "model": model,
        "messages": messages,
        "temperature": temperature,
        "stream": False,
    }
    if max_tokens is not None:
        payload["max_tokens"] = max_tokens

    start = time.perf_counter()
    response = client.post("chat/completions", json=payload)
    response.raise_for_status()
    latency = time.perf_counter() - start
    return response.json(), latency


def generate_translation(
    client: httpx.Client,
    model: str,
    segment: dict[str, Any],
    target_language: str,
    extra_instruction: str,
    temperature: float,
    max_tokens: int | None,
) -> dict[str, Any]:
    messages = build_messages(segment, target_language, extra_instruction)
    payload, latency = request_translation(
        client=client,
        model=model,
        messages=messages,
        temperature=temperature,
        max_tokens=max_tokens,
    )
    translation_text, finish_reason = extract_message_text(payload)
    usage = payload.get("usage", {})
    prompt_tokens = usage.get("prompt_tokens")
    completion_tokens = usage.get("completion_tokens")
    total_tokens = usage.get("total_tokens")
    output_chars = len(translation_text)

    return {
        "translation_text": translation_text,
        "output_chars": output_chars,
        "latency_seconds": round(latency, 4),
        "chars_per_second": round(output_chars / latency, 4) if latency > 0 else None,
        "prompt_tokens": prompt_tokens,
        "completion_tokens": completion_tokens,
        "total_tokens": total_tokens,
        "tokens_per_second": round(completion_tokens / latency, 4)
        if completion_tokens and latency > 0
        else None,
        "finish_reason": finish_reason,
    }


def extract_message_text(payload: dict[str, Any]) -> tuple[str, str | None]:
    choices = payload.get("choices", [])
    if not choices:
        raise ValueError("Model response does not contain any choices.")

    choice = choices[0]
    finish_reason = choice.get("finish_reason")
    message = choice.get("message", {})
    content = message.get("content", "")

    if isinstance(content, list):
        text_parts: list[str] = []
        for part in content:
            if isinstance(part, dict) and part.get("type") == "text":
                text_parts.append(str(part.get("text", "")))
        content = "".join(text_parts)

    if not isinstance(content, str):
        content = str(content)

    return cleanup_translation_output(content), finish_reason


def strip_thinking_tags(content: str) -> str:
    without_closed_blocks = re.sub(r"<think\b[^>]*>.*?</think>", "", content, flags=re.IGNORECASE | re.DOTALL)
    without_open_blocks = re.sub(r"<think\b[^>]*>.*$", "", without_closed_blocks, flags=re.IGNORECASE | re.DOTALL)
    return without_open_blocks


def cleanup_translation_output(content: str) -> str:
    cleaned = strip_thinking_tags(content).strip()
    normalized_lines = [line.strip() for line in cleaned.splitlines()]
    if normalized_lines and normalized_lines[0].lower().startswith("segment id:"):
        normalized_lines = normalized_lines[1:]
    if normalized_lines and normalized_lines[0].lower().startswith("title:"):
        title = normalized_lines[0].split(":", 1)[1].strip()
        if len(normalized_lines) > 1 and normalized_lines[1].lower().startswith("source text:"):
            first_body_line = normalized_lines[1].split(":", 1)[1].strip()
            body_lines = [line for line in [first_body_line, *normalized_lines[2:]] if line]
            body = "\n".join(body_lines).strip()
            return f"{title}\n\n{body}".strip()

    xml_match = re.fullmatch(
        r"\s*<title>\s*(?P<title>.*?)\s*</title>\s*<source_text>\s*(?P<body>.*?)\s*</source_text>\s*",
        cleaned,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if xml_match:
        title = xml_match.group("title").strip()
        body = xml_match.group("body").strip()
        return f"{title}\n\n{body}".strip()

    labeled_match = re.search(
        r"(?:\[\s*Title\s*\]|Title)\s*\n(?P<title>.*?)\n+(?:\[\s*Source Text\s*\]|Source Text)\s*\n(?P<body>.*)",
        cleaned,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if labeled_match:
        title = labeled_match.group("title").strip()
        body = labeled_match.group("body").strip()
        return f"{title}\n\n{body}".strip()

    return cleaned


def safe_slug(value: str) -> str:
    slug = re.sub(r"[^0-9A-Za-z._-]+", "-", value).strip("-").lower()
    return slug or "model"


def append_jsonl(path: Path, payload: dict[str, Any]) -> None:
    with path.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(payload, ensure_ascii=False) + "\n")


def summarize_run(
    dataset: dict[str, Any],
    records: list[dict[str, Any]],
    model: str,
    args: argparse.Namespace,
    started_at: datetime,
    finished_at: datetime,
) -> dict[str, Any]:
    success_records = [record for record in records if not record.get("error")]
    failed_records = [record for record in records if record.get("error")]

    total_prompt_tokens = sum(int(record.get("prompt_tokens") or 0) for record in success_records)
    total_completion_tokens = sum(int(record.get("completion_tokens") or 0) for record in success_records)
    total_output_chars = sum(int(record.get("output_chars") or 0) for record in success_records)
    total_latency = sum(float(record.get("latency_seconds") or 0.0) for record in success_records)
    avg_latency = total_latency / len(success_records) if success_records else 0.0
    avg_chars_per_second = total_output_chars / total_latency if total_latency > 0 else 0.0
    avg_tokens_per_second = total_completion_tokens / total_latency if total_latency > 0 else 0.0
    reference_records = [record for record in records if record.get("reference_translation_text")]
    reference_failed = [record for record in records if record.get("reference_error")]

    return {
        "dataset_id": dataset.get("dataset_id"),
        "dataset_version": dataset.get("version"),
        "dataset_name": dataset.get("name"),
        "model": model,
        "reference_model": args.reference_model,
        "base_url": args.base_url,
        "target_language": args.target_language,
        "temperature": args.temperature,
        "reference_temperature": args.reference_temperature,
        "max_tokens": args.max_tokens,
        "max_chars": args.max_chars,
        "segments_total": len(records),
        "segments_succeeded": len(success_records),
        "segments_failed": len(failed_records),
        "reference_segments_available": len(reference_records),
        "reference_segments_failed": len(reference_failed),
        "started_at": started_at.isoformat(),
        "finished_at": finished_at.isoformat(),
        "wall_time_seconds": (finished_at - started_at).total_seconds(),
        "average_latency_seconds": round(avg_latency, 4),
        "total_prompt_tokens": total_prompt_tokens,
        "total_completion_tokens": total_completion_tokens,
        "total_output_chars": total_output_chars,
        "average_chars_per_second": round(avg_chars_per_second, 4),
        "average_completion_tokens_per_second": round(avg_tokens_per_second, 4),
    }


def write_summary_json(path: Path, summary: dict[str, Any]) -> None:
    path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")


def write_translations_json(
    path: Path,
    dataset: dict[str, Any],
    summary: dict[str, Any],
    records: list[dict[str, Any]],
) -> None:
    payload = {
        "dataset_id": dataset.get("dataset_id"),
        "dataset_version": dataset.get("version"),
        "dataset_name": dataset.get("name"),
        "run_summary": summary,
        "segments": [
            {
                "id": record["segment_id"],
                "title": record["title"],
                "category": record.get("category"),
                "source_text": record["source_text"],
                "reference_translation_text": record.get("reference_translation_text", ""),
                "reference_source": record.get("reference_source"),
                "reference_model": record.get("reference_model"),
                "reference_error": record.get("reference_error"),
                "translation_text": record.get("translation_text", ""),
                "latency_seconds": record.get("latency_seconds"),
                "prompt_tokens": record.get("prompt_tokens"),
                "completion_tokens": record.get("completion_tokens"),
                "finish_reason": record.get("finish_reason"),
                "error": record.get("error"),
            }
            for record in records
        ],
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def autosize_worksheet(worksheet: Any, widths: dict[str, int] | None = None) -> None:
    widths = widths or {}
    for column_cells in worksheet.columns:
        column_letter = column_cells[0].column_letter
        if column_letter in widths:
            worksheet.column_dimensions[column_letter].width = widths[column_letter]
            continue

        max_length = 0
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, min(len(value), 60))
        worksheet.column_dimensions[column_letter].width = max_length + 2


def write_excel(path: Path, summary: dict[str, Any], records: list[dict[str, Any]]) -> None:
    workbook = Workbook()
    review_sheet = workbook.active
    review_sheet.title = "review"

    review_headers = [
        "segment_id",
        "title",
        "category",
        "source_text",
        "reference_translation",
        "model_translation",
        "reference_source",
        "candidate_model",
        "reference_model",
        "candidate_latency_seconds",
        "review_score",
        "review_notes",
    ]
    review_sheet.append(review_headers)
    for cell in review_sheet[1]:
        cell.font = Font(bold=True)

    for record in records:
        review_sheet.append(
            [
                record.get("segment_id"),
                record.get("title"),
                record.get("category"),
                record.get("source_text"),
                record.get("reference_translation_text"),
                record.get("translation_text"),
                record.get("reference_source"),
                summary.get("model"),
                record.get("reference_model") or summary.get("reference_model"),
                record.get("latency_seconds"),
                "",
                "",
            ]
        )

    for row in review_sheet.iter_rows(min_row=2):
        row[3].alignment = Alignment(wrap_text=True, vertical="top")
        row[4].alignment = Alignment(wrap_text=True, vertical="top")
        row[5].alignment = Alignment(wrap_text=True, vertical="top")
        row[11].alignment = Alignment(wrap_text=True, vertical="top")

    summary_sheet = workbook.create_sheet("summary")

    summary_sheet["A1"] = "Metric"
    summary_sheet["B1"] = "Value"
    summary_sheet["A1"].font = summary_sheet["B1"].font = Font(bold=True)

    for row_index, (key, value) in enumerate(summary.items(), start=2):
        summary_sheet.cell(row=row_index, column=1, value=key)
        summary_sheet.cell(row=row_index, column=2, value=value)

    results_sheet = workbook.create_sheet("results")
    headers = [
        "segment_id",
        "title",
        "category",
        "input_chars",
        "reference_translation_text",
        "reference_source",
        "reference_model",
        "reference_output_chars",
        "reference_latency_seconds",
        "reference_prompt_tokens",
        "reference_completion_tokens",
        "reference_total_tokens",
        "reference_tokens_per_second",
        "reference_finish_reason",
        "reference_error",
        "output_chars",
        "latency_seconds",
        "chars_per_second",
        "prompt_tokens",
        "completion_tokens",
        "total_tokens",
        "tokens_per_second",
        "finish_reason",
        "error",
        "source_text",
        "translation_text",
    ]
    results_sheet.append(headers)
    for cell in results_sheet[1]:
        cell.font = Font(bold=True)

    for record in records:
        results_sheet.append(
            [
                record.get("segment_id"),
                record.get("title"),
                record.get("category"),
                record.get("input_chars"),
                record.get("reference_translation_text"),
                record.get("reference_source"),
                record.get("reference_model"),
                record.get("reference_output_chars"),
                record.get("reference_latency_seconds"),
                record.get("reference_prompt_tokens"),
                record.get("reference_completion_tokens"),
                record.get("reference_total_tokens"),
                record.get("reference_tokens_per_second"),
                record.get("reference_finish_reason"),
                record.get("reference_error"),
                record.get("output_chars"),
                record.get("latency_seconds"),
                record.get("chars_per_second"),
                record.get("prompt_tokens"),
                record.get("completion_tokens"),
                record.get("total_tokens"),
                record.get("tokens_per_second"),
                record.get("finish_reason"),
                record.get("error"),
                record.get("source_text"),
                record.get("translation_text"),
            ]
        )

    for row in results_sheet.iter_rows(min_row=2):
        row[4].alignment = Alignment(wrap_text=True, vertical="top")
        row[24].alignment = Alignment(wrap_text=True, vertical="top")
        row[25].alignment = Alignment(wrap_text=True, vertical="top")

    review_sheet.freeze_panes = "A2"
    summary_sheet.freeze_panes = "A2"
    results_sheet.freeze_panes = "A2"
    autosize_worksheet(review_sheet, {"B": 24, "D": 52, "E": 52, "F": 52, "G": 18, "H": 24, "I": 24, "L": 28})
    autosize_worksheet(summary_sheet, {"A": 38, "B": 32})
    autosize_worksheet(results_sheet, {"B": 28, "E": 52, "O": 28, "X": 36, "Y": 52, "Z": 52})
    workbook.save(path)


def load_jsonl(path: Path) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for line in path.read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        payload = json.loads(stripped)
        if isinstance(payload, dict):
            records.append(payload)
    return records


def write_jsonl(path: Path, records: list[dict[str, Any]]) -> None:
    with path.open("w", encoding="utf-8") as handle:
        for record in records:
            handle.write(json.dumps(record, ensure_ascii=False) + "\n")


def sanitize_run_record(record: dict[str, Any]) -> tuple[dict[str, Any], bool]:
    sanitized = dict(record)
    changed = False

    for field in ("translation_text", "reference_translation_text"):
        current_value = sanitized.get(field)
        if isinstance(current_value, str):
            cleaned_value = cleanup_translation_output(current_value)
            if cleaned_value != current_value:
                sanitized[field] = cleaned_value
                changed = True

    translation_text = str(sanitized.get("translation_text") or "")
    reference_text = str(sanitized.get("reference_translation_text") or "")
    output_chars = len(translation_text)
    reference_output_chars = len(reference_text) if reference_text else sanitized.get("reference_output_chars")
    if sanitized.get("output_chars") != output_chars:
        sanitized["output_chars"] = output_chars
        changed = True
    if sanitized.get("reference_output_chars") != reference_output_chars:
        sanitized["reference_output_chars"] = reference_output_chars
        changed = True

    latency = float(sanitized.get("latency_seconds") or 0.0)
    reference_latency = float(sanitized.get("reference_latency_seconds") or 0.0)
    chars_per_second = round(output_chars / latency, 4) if latency > 0 else None
    reference_chars_per_second = round(len(reference_text) / reference_latency, 4) if reference_text and reference_latency > 0 else None
    if sanitized.get("chars_per_second") != chars_per_second:
        sanitized["chars_per_second"] = chars_per_second
        changed = True
    if reference_text and sanitized.get("reference_chars_per_second") != reference_chars_per_second:
        sanitized["reference_chars_per_second"] = reference_chars_per_second
        changed = True

    return sanitized, changed


def refresh_summary_metrics(summary: dict[str, Any], records: list[dict[str, Any]]) -> dict[str, Any]:
    refreshed = dict(summary)
    success_records = [record for record in records if not record.get("error")]
    failed_records = [record for record in records if record.get("error")]
    reference_records = [record for record in records if record.get("reference_translation_text")]
    reference_failed = [record for record in records if record.get("reference_error")]

    total_prompt_tokens = sum(int(record.get("prompt_tokens") or 0) for record in success_records)
    total_completion_tokens = sum(int(record.get("completion_tokens") or 0) for record in success_records)
    total_output_chars = sum(int(record.get("output_chars") or 0) for record in success_records)
    total_latency = sum(float(record.get("latency_seconds") or 0.0) for record in success_records)
    avg_latency = total_latency / len(success_records) if success_records else 0.0
    avg_chars_per_second = total_output_chars / total_latency if total_latency > 0 else 0.0
    avg_tokens_per_second = total_completion_tokens / total_latency if total_latency > 0 else 0.0

    refreshed.update(
        {
            "segments_total": len(records),
            "segments_succeeded": len(success_records),
            "segments_failed": len(failed_records),
            "reference_segments_available": len(reference_records),
            "reference_segments_failed": len(reference_failed),
            "average_latency_seconds": round(avg_latency, 4),
            "total_prompt_tokens": total_prompt_tokens,
            "total_completion_tokens": total_completion_tokens,
            "total_output_chars": total_output_chars,
            "average_chars_per_second": round(avg_chars_per_second, 4),
            "average_completion_tokens_per_second": round(avg_tokens_per_second, 4),
        }
    )
    return refreshed


def get_default_dataset_id() -> str | None:
    try:
        return str(load_dataset(DEFAULT_DATASET).get("dataset_id") or "").strip() or None
    except Exception:  # noqa: BLE001
        return None


def load_run_bundle(run_dir: Path) -> dict[str, Any] | None:
    summary_path = run_dir / "summary.json"
    translations_path = run_dir / "translations.json"
    if not summary_path.exists() or not translations_path.exists():
        return None

    summary = json.loads(summary_path.read_text(encoding="utf-8"))
    translations = json.loads(translations_path.read_text(encoding="utf-8"))
    raw_segments = translations.get("segments", [])
    if not isinstance(raw_segments, list):
        return None
    segments = []
    for record in raw_segments:
        if isinstance(record, dict):
            sanitized_record, _ = sanitize_run_record(record)
            segments.append(sanitized_record)

    started_at_raw = str(summary.get("started_at") or "")
    try:
        started_at = datetime.fromisoformat(started_at_raw) if started_at_raw else datetime.min
    except ValueError:
        started_at = datetime.min

    return {
        "run_dir": run_dir,
        "summary": summary,
        "segments": segments,
        "started_at": started_at,
    }


def select_latest_runs(
    runs_dir: Path,
    dataset_id: str,
    target_language: str | None,
    requested_models: list[str] | None,
) -> list[dict[str, Any]]:
    latest_by_model: dict[str, dict[str, Any]] = {}
    requested = {model.strip() for model in requested_models or [] if model and model.strip()}

    if not runs_dir.exists():
        raise FileNotFoundError(f"Runs directory does not exist: {runs_dir}")

    for child in sorted(runs_dir.iterdir()):
        if not child.is_dir():
            continue
        bundle = load_run_bundle(child)
        if not bundle:
            continue

        summary = bundle["summary"]
        model = str(summary.get("model") or "").strip()
        if not model:
            continue
        if str(summary.get("dataset_id") or "").strip() != dataset_id:
            continue
        if target_language and str(summary.get("target_language") or "").strip() != target_language:
            continue
        if requested and model not in requested:
            continue

        current = latest_by_model.get(model)
        current_score = (
            int(current["summary"].get("segments_succeeded") or 0) > 0 if current else False,
            current["started_at"] if current else datetime.min,
        )
        candidate_score = (
            int(summary.get("segments_succeeded") or 0) > 0,
            bundle["started_at"],
        )
        if current is None or candidate_score > current_score:
            latest_by_model[model] = bundle

    bundles = sorted(latest_by_model.values(), key=lambda item: str(item["summary"].get("model") or ""))
    if requested:
        missing = sorted(requested - {str(bundle["summary"].get("model") or "") for bundle in bundles})
        if missing:
            print(f"Warning: no matching runs found for models: {', '.join(missing)}", file=sys.stderr)
    return bundles


def build_comparison_rows(bundles: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], dict[str, dict[str, dict[str, Any]]]]:
    segment_catalog: dict[str, dict[str, Any]] = {}
    model_records: dict[str, dict[str, dict[str, Any]]] = {}

    for bundle in bundles:
        model = str(bundle["summary"].get("model") or "")
        records_for_model: dict[str, dict[str, Any]] = {}
        for record in bundle["segments"]:
            segment_id = str(record.get("id") or record.get("segment_id") or "").strip()
            if not segment_id:
                continue

            records_for_model[segment_id] = record
            catalog_entry = segment_catalog.setdefault(
                segment_id,
                {
                    "segment_id": segment_id,
                    "title": str(record.get("title") or "").strip(),
                    "category": str(record.get("category") or "").strip(),
                    "source_text": str(record.get("source_text") or "").strip(),
                    "reference_translation_text": str(record.get("reference_translation_text") or "").strip(),
                },
            )
            if not catalog_entry["title"]:
                catalog_entry["title"] = str(record.get("title") or "").strip()
            if not catalog_entry["category"]:
                catalog_entry["category"] = str(record.get("category") or "").strip()
            if not catalog_entry["source_text"]:
                catalog_entry["source_text"] = str(record.get("source_text") or "").strip()
            if not catalog_entry["reference_translation_text"]:
                catalog_entry["reference_translation_text"] = str(record.get("reference_translation_text") or "").strip()

        model_records[model] = records_for_model

    ordered_rows = [segment_catalog[segment_id] for segment_id in sorted(segment_catalog)]
    return ordered_rows, model_records


def write_combined_report_excel(
    path: Path,
    bundles: list[dict[str, Any]],
    dataset_id: str,
    target_language: str | None,
) -> None:
    ordered_rows, model_records = build_comparison_rows(bundles)
    workbook = Workbook()
    ordered_models = [str(bundle["summary"].get("model") or "") for bundle in bundles]
    editable_fill = PatternFill(fill_type="solid", fgColor="FFF2CC")

    comparison_sheet = workbook.active
    comparison_sheet.title = "comparison"

    comparison_headers = [
        "segment_id",
        "title",
        "category",
        "source_text",
        "reference_translation",
    ]
    for model in ordered_models:
        comparison_headers.extend(
            [
                f"{model} | translation",
                f"{model} | latency_seconds",
                f"{model} | completion_tokens_per_second",
                f"{model} | chars_per_second",
                f"{model} | error",
            ]
        )
    comparison_sheet.append(comparison_headers)
    for cell in comparison_sheet[1]:
        cell.font = Font(bold=True)

    for row_data in ordered_rows:
        row = [
            row_data["segment_id"],
            row_data["title"],
            row_data["category"],
            row_data["source_text"],
            row_data["reference_translation_text"],
        ]
        for model in ordered_models:
            record = model_records.get(model, {}).get(row_data["segment_id"], {})
            row.extend(
                [
                    record.get("translation_text"),
                    record.get("latency_seconds"),
                    record.get("tokens_per_second"),
                    record.get("chars_per_second"),
                    record.get("error"),
                ]
            )
        comparison_sheet.append(row)

    for row in comparison_sheet.iter_rows(min_row=2):
        row[3].alignment = Alignment(wrap_text=True, vertical="top")
        row[4].alignment = Alignment(wrap_text=True, vertical="top")
        for column_index in range(5, len(comparison_headers), 5):
            row[column_index].alignment = Alignment(wrap_text=True, vertical="top")
            row[column_index + 4].alignment = Alignment(wrap_text=True, vertical="top")

    long_results_sheet = workbook.create_sheet("long_results")
    long_results_headers = [
        "dataset_id",
        "target_language",
        "segment_id",
        "title",
        "category",
        "candidate_model",
        "source_text",
        "reference_translation",
        "candidate_translation",
        "candidate_error",
        "latency_seconds",
        "completion_tokens_per_second",
        "chars_per_second",
        "prompt_tokens",
        "completion_tokens",
        "finish_reason",
        "run_dir",
    ]
    long_results_sheet.append(long_results_headers)
    for cell in long_results_sheet[1]:
        cell.font = Font(bold=True)

    long_result_rows: list[dict[str, Any]] = []
    for bundle in bundles:
        model = str(bundle["summary"].get("model") or "")
        run_dir = str(bundle["run_dir"])
        for row_data in ordered_rows:
            record = model_records.get(model, {}).get(row_data["segment_id"], {})
            row_payload = {
                "dataset_id": dataset_id,
                "target_language": target_language or "",
                "segment_id": row_data["segment_id"],
                "title": row_data["title"],
                "category": row_data["category"],
                "candidate_model": model,
                "source_text": row_data["source_text"],
                "reference_translation": row_data["reference_translation_text"],
                "candidate_translation": record.get("translation_text"),
                "candidate_error": record.get("error"),
                "latency_seconds": record.get("latency_seconds"),
                "completion_tokens_per_second": record.get("tokens_per_second"),
                "chars_per_second": record.get("chars_per_second"),
                "prompt_tokens": record.get("prompt_tokens"),
                "completion_tokens": record.get("completion_tokens"),
                "finish_reason": record.get("finish_reason"),
                "run_dir": run_dir,
            }
            long_result_rows.append(row_payload)
            long_results_sheet.append(list(row_payload.values()))

    for row in long_results_sheet.iter_rows(min_row=2):
        row[6].alignment = Alignment(wrap_text=True, vertical="top")
        row[7].alignment = Alignment(wrap_text=True, vertical="top")
        row[8].alignment = Alignment(wrap_text=True, vertical="top")
        row[9].alignment = Alignment(wrap_text=True, vertical="top")

    judge_results_sheet = workbook.create_sheet("judge_results")
    judge_results_headers = [
        "dataset_id",
        "target_language",
        "segment_id",
        "title",
        "category",
        "candidate_model",
        "source_text",
        "reference_translation",
        "candidate_translation",
        "candidate_error",
        "latency_seconds",
        "completion_tokens_per_second",
        "chars_per_second",
        "run_dir",
        "judge_model",
        "judge_status",
        "faithfulness_score",
        "completeness_score",
        "fluency_score",
        "terminology_score",
        "format_preservation_score",
        "hallucination_penalty",
        "overall_score",
        "confidence",
        "needs_review",
        "judge_notes",
    ]
    judge_results_sheet.append(judge_results_headers)
    for cell in judge_results_sheet[1]:
        cell.font = Font(bold=True)

    for row_payload in long_result_rows:
        judge_results_sheet.append(
            [
                row_payload["dataset_id"],
                row_payload["target_language"],
                row_payload["segment_id"],
                row_payload["title"],
                row_payload["category"],
                row_payload["candidate_model"],
                row_payload["source_text"],
                row_payload["reference_translation"],
                row_payload["candidate_translation"],
                row_payload["candidate_error"],
                row_payload["latency_seconds"],
                row_payload["completion_tokens_per_second"],
                row_payload["chars_per_second"],
                row_payload["run_dir"],
                "",
                "pending",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
            ]
        )

    for row in judge_results_sheet.iter_rows(min_row=2):
        row[6].alignment = Alignment(wrap_text=True, vertical="top")
        row[7].alignment = Alignment(wrap_text=True, vertical="top")
        row[8].alignment = Alignment(wrap_text=True, vertical="top")
        row[9].alignment = Alignment(wrap_text=True, vertical="top")
        row[25].alignment = Alignment(wrap_text=True, vertical="top")
        for cell in row[14:26]:
            cell.fill = editable_fill

    judge_summary_sheet = workbook.create_sheet("judge_summary")
    judge_summary_headers = [
        "candidate_model",
        "judged_rows",
        "avg_overall_score",
        "avg_faithfulness",
        "avg_completeness",
        "avg_fluency",
        "avg_terminology",
        "avg_format_preservation",
        "avg_hallucination_penalty",
        "avg_confidence",
        "segments_succeeded",
        "avg_latency_seconds",
        "avg_completion_tokens_per_second",
        "avg_chars_per_second",
        "quality_rank",
        "speed_rank",
        "summary_notes",
    ]
    judge_summary_sheet.append(judge_summary_headers)
    for cell in judge_summary_sheet[1]:
        cell.font = Font(bold=True)

    model_summary_by_id = {str(bundle["summary"].get("model") or ""): bundle["summary"] for bundle in bundles}
    judge_summary_last_row = len(ordered_models) + 1
    for row_index, model in enumerate(ordered_models, start=2):
        summary = model_summary_by_id.get(model, {})
        judge_summary_sheet.append(
            [
                model,
                f'=COUNTIFS(judge_results!$F:$F,$A{row_index},judge_results!$W:$W,">="&0)',
                f'=IFERROR(AVERAGEIFS(judge_results!$W:$W,judge_results!$F:$F,$A{row_index},judge_results!$W:$W,">="&0),"")',
                f'=IFERROR(AVERAGEIFS(judge_results!$Q:$Q,judge_results!$F:$F,$A{row_index},judge_results!$Q:$Q,">="&0),"")',
                f'=IFERROR(AVERAGEIFS(judge_results!$R:$R,judge_results!$F:$F,$A{row_index},judge_results!$R:$R,">="&0),"")',
                f'=IFERROR(AVERAGEIFS(judge_results!$S:$S,judge_results!$F:$F,$A{row_index},judge_results!$S:$S,">="&0),"")',
                f'=IFERROR(AVERAGEIFS(judge_results!$T:$T,judge_results!$F:$F,$A{row_index},judge_results!$T:$T,">="&0),"")',
                f'=IFERROR(AVERAGEIFS(judge_results!$U:$U,judge_results!$F:$F,$A{row_index},judge_results!$U:$U,">="&0),"")',
                f'=IFERROR(AVERAGEIFS(judge_results!$V:$V,judge_results!$F:$F,$A{row_index},judge_results!$V:$V,">="&0),"")',
                f'=IFERROR(AVERAGEIFS(judge_results!$X:$X,judge_results!$F:$F,$A{row_index},judge_results!$X:$X,">="&0),"")',
                summary.get("segments_succeeded"),
                summary.get("average_latency_seconds"),
                summary.get("average_completion_tokens_per_second"),
                summary.get("average_chars_per_second"),
                f'=IF($C{row_index}="","",RANK.EQ($C{row_index},$C$2:$C${judge_summary_last_row},0))',
                f'=IF($M{row_index}="","",RANK.EQ($M{row_index},$M$2:$M${judge_summary_last_row},0))',
                "",
            ]
        )

    model_summary_sheet = workbook.create_sheet("model_summary")
    model_summary_headers = [
        "model",
        "dataset_id",
        "target_language",
        "run_dir",
        "started_at",
        "segments_succeeded",
        "segments_failed",
        "average_latency_seconds",
        "average_completion_tokens_per_second",
        "average_chars_per_second",
        "total_completion_tokens",
        "total_output_chars",
        "wall_time_seconds",
    ]
    model_summary_sheet.append(model_summary_headers)
    for cell in model_summary_sheet[1]:
        cell.font = Font(bold=True)

    for bundle in bundles:
        summary = bundle["summary"]
        model_summary_sheet.append(
            [
                summary.get("model"),
                summary.get("dataset_id"),
                summary.get("target_language"),
                str(bundle["run_dir"]),
                summary.get("started_at"),
                summary.get("segments_succeeded"),
                summary.get("segments_failed"),
                summary.get("average_latency_seconds"),
                summary.get("average_completion_tokens_per_second"),
                summary.get("average_chars_per_second"),
                summary.get("total_completion_tokens"),
                summary.get("total_output_chars"),
                summary.get("wall_time_seconds"),
                ]
            )

    meta_sheet = workbook.create_sheet("report_meta")
    meta_sheet["A1"] = "field"
    meta_sheet["B1"] = "value"
    meta_sheet["A1"].font = meta_sheet["B1"].font = Font(bold=True)
    meta_rows = [
        ("dataset_id", dataset_id),
        ("target_language", target_language or ""),
        ("models", ", ".join(ordered_models)),
        ("generated_at", datetime.now().astimezone().isoformat()),
        ("judge_workflow", "Use long_results as read-only input. Fill scores only in judge_results columns O:Z."),
        ("judge_scale", "Use 0-10 for faithfulness, completeness, fluency, terminology, format preservation, overall score, and confidence."),
        ("hallucination_penalty", "Use 0-10 where higher means worse hallucination or unsupported additions."),
        ("judge_status", "Recommended values: pending, scored, failed, needs_review."),
        ("needs_review", "Set YES when translation has serious issues or the judge has low confidence."),
        ("multi_judge_hint", "If you want multiple judge models, duplicate judge_results before sending it to another judge model, then merge later."),
        ("do_not_modify", "Do not rewrite comparison, long_results, or model_summary when scoring."),
    ]
    for row_index, (field_name, value) in enumerate(meta_rows, start=2):
        meta_sheet.cell(row=row_index, column=1, value=field_name).font = Font(bold=True)
        meta_sheet.cell(row=row_index, column=2, value=value)

    comparison_sheet.freeze_panes = "A2"
    long_results_sheet.freeze_panes = "A2"
    judge_results_sheet.freeze_panes = "A2"
    judge_summary_sheet.freeze_panes = "A2"
    model_summary_sheet.freeze_panes = "A2"
    autosize_worksheet(comparison_sheet, {"B": 24, "D": 52, "E": 52})
    autosize_worksheet(long_results_sheet, {"D": 24, "G": 52, "H": 52, "I": 52, "J": 28, "Q": 72})
    autosize_worksheet(judge_results_sheet, {"D": 24, "G": 52, "H": 52, "I": 52, "J": 28, "N": 72, "Z": 40})
    autosize_worksheet(judge_summary_sheet, {"A": 28, "Q": 32})
    autosize_worksheet(model_summary_sheet, {"A": 28, "B": 24, "C": 18, "D": 72, "E": 28})
    autosize_worksheet(meta_sheet, {"A": 18, "B": 72})
    workbook.save(path)


def format_http_error(error: Exception) -> str:
    if isinstance(error, httpx.HTTPStatusError):
        text = error.response.text.strip()
        if len(text) > 400:
            text = f"{text[:400]}..."
        return f"HTTP {error.response.status_code}: {text}"
    return str(error)


def handle_run(args: argparse.Namespace) -> int:
    dataset = load_dataset(args.dataset)
    segments = []
    for segment in dataset["segments"]:
        segments.extend(split_segment(segment, args.max_chars))
    segments = filter_segments(segments, args.segment_ids, args.limit)

    if not segments:
        print("No segments matched the requested filters.", file=sys.stderr)
        return 1

    started_at = datetime.now().astimezone()
    with make_client(args.base_url, args.timeout) as client:
        models = list_models(client)
        if not models:
            print("LM Studio did not return any models.", file=sys.stderr)
            return 1
        available_model_ids = {str(model["id"]) for model in models}
        if args.model:
            if args.model not in available_model_ids:
                print(f"Model `{args.model}` was not returned by LM Studio.", file=sys.stderr)
                return 1
            selected_model = args.model
        else:
            selected_model = choose_model(models)
        if args.reference_model and args.reference_model not in available_model_ids:
            print(f"Reference model `{args.reference_model}` was not returned by LM Studio.", file=sys.stderr)
            return 1

        timestamp = started_at.strftime("%Y%m%d_%H%M%S")
        run_dir = args.output_dir / f"{timestamp}_{safe_slug(selected_model)}_{dataset.get('dataset_id', 'dataset')}"
        run_dir.mkdir(parents=True, exist_ok=True)
        results_path = run_dir / "results.jsonl"
        summary_path = run_dir / "summary.json"
        translations_path = run_dir / "translations.json"
        excel_path = run_dir / "benchmark.xlsx"

        records: list[dict[str, Any]] = []
        for index, segment in enumerate(segments, start=1):
            print(f"[{index}/{len(segments)}] {segment['id']}  {segment['title']}", flush=True)
            record: dict[str, Any] = {
                "segment_id": segment["id"],
                "title": segment["title"],
                "category": segment.get("category", ""),
                "source_text": segment["text"],
                "input_chars": segment["input_chars"],
                "reference_translation_text": "",
                "reference_source": "",
                "reference_model": args.reference_model,
                "reference_output_chars": None,
                "reference_latency_seconds": None,
                "reference_prompt_tokens": None,
                "reference_completion_tokens": None,
                "reference_total_tokens": None,
                "reference_tokens_per_second": None,
                "reference_finish_reason": None,
                "reference_error": None,
                "translation_text": "",
                "output_chars": 0,
                "latency_seconds": None,
                "chars_per_second": None,
                "prompt_tokens": None,
                "completion_tokens": None,
                "total_tokens": None,
                "tokens_per_second": None,
                "finish_reason": None,
                "error": None,
            }

            reference_translation = segment.get("reference_translation")
            if isinstance(reference_translation, str) and reference_translation.strip():
                record["reference_translation_text"] = reference_translation.strip()
                record["reference_source"] = "dataset"
                record["reference_output_chars"] = len(record["reference_translation_text"])
            elif args.reference_model:
                try:
                    reference_result = generate_translation(
                        client=client,
                        model=args.reference_model,
                        segment=segment,
                        target_language=args.target_language,
                        extra_instruction=args.extra_instruction,
                        temperature=args.reference_temperature,
                        max_tokens=args.max_tokens,
                    )
                    record.update(
                        {
                            "reference_translation_text": reference_result["translation_text"],
                            "reference_source": "model",
                            "reference_model": args.reference_model,
                            "reference_output_chars": reference_result["output_chars"],
                            "reference_latency_seconds": reference_result["latency_seconds"],
                            "reference_prompt_tokens": reference_result["prompt_tokens"],
                            "reference_completion_tokens": reference_result["completion_tokens"],
                            "reference_total_tokens": reference_result["total_tokens"],
                            "reference_tokens_per_second": reference_result["tokens_per_second"],
                            "reference_finish_reason": reference_result["finish_reason"],
                        }
                    )
                except Exception as error:  # noqa: BLE001
                    record["reference_source"] = "model"
                    record["reference_error"] = format_http_error(error)

            try:
                candidate_result = generate_translation(
                    client=client,
                    model=selected_model,
                    segment=segment,
                    target_language=args.target_language,
                    extra_instruction=args.extra_instruction,
                    temperature=args.temperature,
                    max_tokens=args.max_tokens,
                )
                record.update(
                    {
                        "translation_text": candidate_result["translation_text"],
                        "output_chars": candidate_result["output_chars"],
                        "latency_seconds": candidate_result["latency_seconds"],
                        "chars_per_second": candidate_result["chars_per_second"],
                        "prompt_tokens": candidate_result["prompt_tokens"],
                        "completion_tokens": candidate_result["completion_tokens"],
                        "total_tokens": candidate_result["total_tokens"],
                        "tokens_per_second": candidate_result["tokens_per_second"],
                        "finish_reason": candidate_result["finish_reason"],
                    }
                )
            except Exception as error:  # noqa: BLE001
                record["error"] = format_http_error(error)
                print(f"  failed: {record['error']}", file=sys.stderr)
                if args.fail_fast:
                    append_jsonl(results_path, record)
                    records.append(record)
                    break

            append_jsonl(results_path, record)
            records.append(record)

    finished_at = datetime.now().astimezone()
    summary = summarize_run(dataset, records, selected_model, args, started_at, finished_at)
    write_summary_json(summary_path, summary)
    write_translations_json(translations_path, dataset, summary, records)
    write_excel(excel_path, summary, records)

    print(f"Run completed: {run_dir}")
    print(f"Summary JSON: {summary_path}")
    print(f"Translations JSON: {translations_path}")
    print(f"Excel: {excel_path}")
    return 0


def handle_report(args: argparse.Namespace) -> int:
    dataset_id = (args.dataset_id or get_default_dataset_id() or "").strip()
    if not dataset_id:
        print("Could not determine dataset id. Pass --dataset-id explicitly.", file=sys.stderr)
        return 1

    bundles = select_latest_runs(
        runs_dir=args.runs_dir,
        dataset_id=dataset_id,
        target_language=args.target_language,
        requested_models=args.models,
    )
    if not bundles:
        print(
            f"No matching runs found for dataset `{dataset_id}` and target language `{args.target_language}`.",
            file=sys.stderr,
        )
        return 1

    if args.output:
        output_path = args.output
        output_path.parent.mkdir(parents=True, exist_ok=True)
    else:
        args.output_dir.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S")
        output_path = args.output_dir / f"{timestamp}_{safe_slug(dataset_id)}_{safe_slug(args.target_language)}_comparison.xlsx"

    write_combined_report_excel(
        path=output_path,
        bundles=bundles,
        dataset_id=dataset_id,
        target_language=args.target_language,
    )

    print(f"Combined report: {output_path}")
    print(f"Models included: {', '.join(str(bundle['summary'].get('model') or '') for bundle in bundles)}")
    return 0


def handle_sanitize(args: argparse.Namespace) -> int:
    if args.run_dirs:
        candidate_dirs: list[Path] = []
        for run_dir in args.run_dirs:
            if run_dir.exists():
                candidate_dirs.append(run_dir)
                continue
            nested = args.runs_dir / run_dir
            if nested.exists():
                candidate_dirs.append(nested)
                continue
            print(f"Warning: run directory not found: {run_dir}", file=sys.stderr)
    else:
        if not args.runs_dir.exists():
            print(f"Runs directory does not exist: {args.runs_dir}", file=sys.stderr)
            return 1
        candidate_dirs = sorted(path for path in args.runs_dir.iterdir() if path.is_dir())

    if not candidate_dirs:
        print("No run directories selected for sanitization.", file=sys.stderr)
        return 1

    updated_runs: list[Path] = []
    skipped_runs: list[Path] = []

    for run_dir in candidate_dirs:
        summary_path = run_dir / "summary.json"
        translations_path = run_dir / "translations.json"
        results_path = run_dir / "results.jsonl"
        excel_path = run_dir / "benchmark.xlsx"
        if not summary_path.exists() or not translations_path.exists() or not results_path.exists():
            skipped_runs.append(run_dir)
            continue

        try:
            original_summary = json.loads(summary_path.read_text(encoding="utf-8"))
            translations_payload = json.loads(translations_path.read_text(encoding="utf-8"))
            original_records = load_jsonl(results_path)
        except Exception as error:  # noqa: BLE001
            print(f"Warning: failed to load {run_dir}: {error}", file=sys.stderr)
            skipped_runs.append(run_dir)
            continue

        sanitized_records: list[dict[str, Any]] = []
        changed = False
        for record in original_records:
            sanitized_record, record_changed = sanitize_run_record(record)
            sanitized_records.append(sanitized_record)
            changed = changed or record_changed

        refreshed_summary = refresh_summary_metrics(original_summary, sanitized_records)
        summary_changed = refreshed_summary != original_summary
        if not changed and not summary_changed:
            continue

        updated_runs.append(run_dir)
        if args.dry_run:
            continue

        dataset_meta = {
            "dataset_id": translations_payload.get("dataset_id") or refreshed_summary.get("dataset_id"),
            "version": translations_payload.get("dataset_version") or refreshed_summary.get("dataset_version"),
            "name": translations_payload.get("dataset_name") or refreshed_summary.get("dataset_name"),
        }
        write_jsonl(results_path, sanitized_records)
        write_summary_json(summary_path, refreshed_summary)
        write_translations_json(translations_path, dataset_meta, refreshed_summary, sanitized_records)
        write_excel(excel_path, refreshed_summary, sanitized_records)

    if args.dry_run:
        print(f"Runs that would be updated: {len(updated_runs)}")
    else:
        print(f"Runs updated: {len(updated_runs)}")
    if updated_runs:
        for run_dir in updated_runs:
            print(f"  {run_dir}")
        if not args.dry_run:
            print("Tip: rerun `uv run lmstudio-benchmark report --target-language <LANG>` to refresh combined reports.")
    if skipped_runs:
        print(f"Runs skipped: {len(skipped_runs)}", file=sys.stderr)
    return 0


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return int(args.handler(args))


if __name__ == "__main__":
    raise SystemExit(main())
