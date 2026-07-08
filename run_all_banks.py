#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from percent_utils import normalize_percent_value

BASE_DIR = Path(__file__).resolve().parent

BANK_SCRIPTS = {
    "esun": "esun_creditcard_disclosure.py",
    "cathay": "cathay_creditcard_disclosure.py",
    "firstbank": "firstbank_creditcard_disclosure.py",
    "feib": "feib_creditcard_disclosure.py",
    "taishin": "taishin_creditcard_disclosure.py",
    "sinopac": "sinopac_creditcard_disclosure.py",
    "dbs": "dbs_creditcard_disclosure.py",
    "fubon": "fubon_creditcard_disclosure.py",
    "ubot": "ubot_creditcard_disclosure.py",
    "ctbc": "ctbc_creditcard_disclosure.py",
}

BANK_ORDER = [
    "ctbc",
    "fubon",
    "cathay",
    "esun",
    "taishin",
    "dbs",
    "ubot",
    "sinopac",
    "firstbank",
    "feib",
]

BANK_NAMES = {
    "esun": "玉山銀行",
    "cathay": "國泰世華銀行",
    "firstbank": "第一銀行",
    "feib": "遠東商銀",
    "taishin": "台新銀行",
    "sinopac": "永豐銀行",
    "dbs": "星展銀行",
    "fubon": "台北富邦銀行",
    "ubot": "聯邦銀行",
    "ctbc": "中國信託商業銀行",
}

BANK_NAME_TO_KEY = {value: key for key, value in BANK_NAMES.items()}

# 卡數類欄位：單位為「張」
CARD_METRIC_KEYS = [
    "circulating_cards",
    "valid_cards",
    "new_cards_this_month",
    "cancelled_cards_this_month",
]

# 金額類欄位：子腳本若回傳仟元欄位，主控腳本統一轉成百萬元欄位
AMOUNT_METRIC_CONVERSIONS = {
    "signed_amount_thousand": "signed_amount_million",
    "revolving_balance_thousand": "revolving_balance_million",
    "installment_balance_not_yet_due_thousand": "installment_balance_not_yet_due_million",
    "cash_advance_amount_thousand": "cash_advance_amount_million",
    "charge_off_amount_this_month_thousand": "charge_off_amount_this_month_million",
    "charge_off_amount_ytd_thousand": "charge_off_amount_ytd_million",
}

# 標準化後建議使用的單位
METRIC_UNITS = {
    "circulating_cards": "張",
    "valid_cards": "張",
    "new_cards_this_month": "張",
    "cancelled_cards_this_month": "張",
    "signed_amount_million": "百萬元",
    "revolving_balance_million": "百萬元",
    "installment_balance_not_yet_due_million": "百萬元",
    "cash_advance_amount_million": "百萬元",
    "charge_off_amount_this_month_million": "百萬元",
    "charge_off_amount_ytd_million": "百萬元",
    "overdue_3m_ratio_percent": "decimal_ratio",
    "overdue_6m_ratio_percent": "decimal_ratio",
    "allowance_coverage_ratio_percent": "decimal_ratio",
}

# 舊欄位來源單位，保留供追溯使用
SOURCE_METRIC_UNITS = {
    "signed_amount_thousand": "仟元",
    "revolving_balance_thousand": "仟元",
    "installment_balance_not_yet_due_thousand": "仟元",
    "cash_advance_amount_thousand": "仟元",
    "charge_off_amount_this_month_thousand": "仟元",
    "charge_off_amount_ytd_thousand": "仟元",
}


def configure_utf8_stdio() -> None:
    """盡量把 stdout / stderr 設為 UTF-8，避免中文輸出亂碼。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            if hasattr(stream, "reconfigure"):
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def zh_print(text: str) -> None:
    """在 Windows Big5 / cp950 console 下，盡量安全輸出中文。"""
    encoding = (getattr(sys.stdout, "encoding", "") or "").lower()
    if "utf" in encoding:
        print(text)
        return
    try:
        safe = text.encode("cp950", errors="replace").decode("cp950", errors="replace")
    except Exception:
        safe = text
    print(safe)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="批次抓取 10 家銀行信用卡財務業務資訊；只回傳 JSON 數據，不產出 Excel。金額統一轉成百萬元，百分比統一轉成小數比率。"
    )
    parser.add_argument(
        "--banks",
        default="all",
        help="all 或逗號分隔銀行代碼，例如 esun,cathay,dbs",
    )
    parser.add_argument(
        "--month",
        default="",
        help="可選，傳給各銀行腳本的月份，例如 115年05月 或 115/5；未指定則由各銀行腳本自行抓最新月份",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=120,
        help="每家銀行子程序逾時秒數，預設 120",
    )
    parser.add_argument(
        "--retry-failed-from",
        default="",
        help="指定前次彙整 JSON 路徑，只重跑其中 failed / partial_success 的銀行",
    )
    parser.add_argument(
        "--retry-status",
        default="failed,partial_success",
        help="搭配 --retry-failed-from 使用，預設重跑 failed,partial_success",
    )
    parser.add_argument(
        "--merge-with-previous",
        action="store_true",
        help="搭配 --retry-failed-from 使用，將本次重跑結果與前次 JSON 其餘銀行合併後再回傳",
    )
    parser.add_argument(
        "--json-output",
        default="",
        help="可選：若指定路徑，會把本次完整 JSON 結果另存成檔案；未指定則只印到 stdout",
    )
    return parser.parse_args()


def resolve_banks(banks_arg: str) -> list[str]:
    if not banks_arg or banks_arg.strip().lower() == "all":
        return list(BANK_ORDER)

    requested = [item.strip().lower() for item in banks_arg.split(",") if item.strip()]
    invalid = [item for item in requested if item not in BANK_SCRIPTS]
    if invalid:
        raise SystemExit(f"不支援的銀行代碼: {', '.join(invalid)}")
    return requested


def resolve_existing_path(path_text: str) -> Path:
    raw = Path(path_text)
    candidates: list[Path] = []

    if raw.is_absolute():
        candidates.append(raw)
    else:
        candidates.append(Path.cwd() / raw)
        candidates.append(BASE_DIR / raw)
        if raw.parts and raw.parts[0] == BASE_DIR.name:
            candidates.append(BASE_DIR.parent / raw)

    seen: set[str] = set()
    for candidate in candidates:
        key = str(candidate.resolve(strict=False))
        if key in seen:
            continue
        seen.add(key)
        if candidate.exists():
            return candidate

    raise SystemExit(f"找不到檔案：{path_text}")


def load_results_json(path_text: str) -> list[dict[str, Any]]:
    """
    讀取前次結果。
    支援兩種格式：
    1. list[dict]：舊版直接存 results list
    2. dict 且含 results：本版 stdout / --json-output 的完整 payload
    """
    path = resolve_existing_path(path_text)
    data = json.loads(path.read_text(encoding="utf-8"))

    if isinstance(data, list):
        return data

    if isinstance(data, dict) and isinstance(data.get("results"), list):
        return data["results"]

    raise SystemExit("前次 JSON 格式錯誤，預期為 list 或含 results 的 dict")


def result_bank_key(result: dict[str, Any]) -> str:
    runner = result.get("_runner") or {}
    key = str(runner.get("bank_key") or "").strip().lower()
    if key in BANK_SCRIPTS:
        return key

    bank_name = str(result.get("bank") or "").strip()
    key = BANK_NAME_TO_KEY.get(bank_name, "")
    return key


def resolve_retry_statuses(text: str) -> set[str]:
    items = {item.strip() for item in str(text or "").split(",") if item.strip()}
    return items or {"failed", "partial_success"}


def determine_retry_banks(previous_results: list[dict[str, Any]], statuses: set[str]) -> list[str]:
    banks: list[str] = []
    for result in previous_results:
        status = str(result.get("status") or "")
        key = result_bank_key(result)
        if status in statuses and key in BANK_SCRIPTS and key not in banks:
            banks.append(key)
    return banks


def sort_results(results: list[dict[str, Any]]) -> list[dict[str, Any]]:
    order_index = {key: idx for idx, key in enumerate(BANK_ORDER)}

    def sort_key(result: dict[str, Any]) -> tuple[int, str]:
        key = result_bank_key(result)
        return (order_index.get(key, len(BANK_ORDER)), key or str(result.get("bank") or ""))

    return sorted(results, key=sort_key)


def merge_results(previous_results: list[dict[str, Any]], rerun_results: list[dict[str, Any]]) -> list[dict[str, Any]]:
    rerun_map = {result_bank_key(item): item for item in rerun_results if result_bank_key(item)}
    merged_map: dict[str, dict[str, Any]] = {}
    extras: list[dict[str, Any]] = []

    for old in previous_results:
        key = result_bank_key(old)
        if key and key in rerun_map:
            merged_map[key] = rerun_map[key]
        elif key:
            merged_map[key] = old
        else:
            extras.append(old)

    for key, item in rerun_map.items():
        if key not in merged_map:
            merged_map[key] = item

    ordered = [merged_map[key] for key in BANK_ORDER if key in merged_map]
    remaining = [item for key, item in merged_map.items() if key not in BANK_ORDER]
    return ordered + sort_results(remaining + extras)


def decode_subprocess_output(raw: bytes | str | None) -> str:
    if raw is None:
        return ""
    if isinstance(raw, str):
        return raw
    for enc in ("utf-8", "utf-8-sig", "cp950", "big5"):
        try:
            return raw.decode(enc)
        except Exception:
            continue
    return raw.decode("utf-8", errors="replace")


def extract_json_from_output(text: str) -> dict[str, Any]:
    """
    從子程序輸出中取出 JSON。
    若子腳本只輸出 JSON，直接解析；若混有 log，會抓第一個 { 到最後一個 }。
    """
    payload = (text or "").strip()
    if not payload:
        raise ValueError("子程序沒有輸出 JSON")

    try:
        return json.loads(payload)
    except json.JSONDecodeError:
        start = payload.find("{")
        end = payload.rfind("}")
        if start >= 0 and end > start:
            return json.loads(payload[start : end + 1])
        raise


def parse_number(value: Any) -> int | float | None:
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return value

    text = str(value).strip().replace(",", "")
    if not text:
        return None
    try:
        if "." in text:
            num = float(text)
            return int(num) if num.is_integer() else num
        return int(text)
    except ValueError:
        return None


def thousand_to_million(value: Any) -> int | float | None:
    """
    將仟元轉成百萬元。
    1 百萬元 = 1,000 仟元
    """
    num = parse_number(value)
    if num is None:
        return None

    converted = num / 1000
    return int(converted) if float(converted).is_integer() else converted


def normalize_metrics(result: dict[str, Any]) -> dict[str, Any]:
    """
    將 metrics 裡六大指標標準化：
    1. 卡數類欄位轉成數字，單位為「張」
    2. 金額類欄位統一轉成「百萬元」
       - signed_amount_thousand -> signed_amount_million
       - revolving_balance_thousand -> revolving_balance_million
    3. 新增 metrics_units 紀錄標準化後欄位單位（百分比欄位為 decimal_ratio）
    4. 新增 metrics_source_units 紀錄原始金額欄位單位
    5. 保留原始仟元欄位，避免影響除錯或追溯來源

    注意：
    - 後續彙整 Excel 或資料庫時，金額請優先取：
      signed_amount_million、revolving_balance_million。
    - 若某些子腳本已直接回傳 *_million，這裡會直接轉成數字，不會再除以 1000。
    """
    metrics = result.get("metrics")
    if not isinstance(metrics, dict):
        result["metrics"] = {}
        result["metrics_units"] = dict(METRIC_UNITS)
        result["metrics_source_units"] = dict(SOURCE_METRIC_UNITS)
        return result

    # 卡數類欄位：轉成數字，單位維持「張」
    for key in CARD_METRIC_KEYS:
        if key in metrics:
            metrics[key] = parse_number(metrics.get(key))

    source_metric_units = {}
    for unit_key in ("metric_units", "metrics_units"):
        units = result.get(unit_key)
        if isinstance(units, dict):
            source_metric_units.update(units)

    percent_metric_keys = [
        "overdue_3m_ratio_percent",
        "overdue_6m_ratio_percent",
        "allowance_coverage_ratio_percent",
    ]
    for key in percent_metric_keys:
        if key in metrics:
            assume_percent_input = str(source_metric_units.get(key) or "").strip() == "%"
            metrics[key] = normalize_percent_value(metrics.get(key), assume_percent_input=assume_percent_input)

    # 金額類欄位：由仟元轉成百萬元，新增 *_million 欄位
    for source_key, target_key in AMOUNT_METRIC_CONVERSIONS.items():
        if source_key in metrics:
            metrics[source_key] = parse_number(metrics.get(source_key))
            metrics[target_key] = thousand_to_million(metrics.get(source_key))

    # 若子腳本已經回傳 million 欄位，也一併標準化成數字
    # 不再除以 1000，避免重複轉換。
    for target_key in AMOUNT_METRIC_CONVERSIONS.values():
        if target_key in metrics:
            metrics[target_key] = parse_number(metrics.get(target_key))

    # 中信轉帳卡簽帳金額：若來源為仟元，也同步補出百萬元欄位。
    if "debit_card_signed_amount_thousand" in metrics:
        metrics["debit_card_signed_amount_thousand"] = parse_number(metrics.get("debit_card_signed_amount_thousand"))
        metrics["debit_card_signed_amount_million"] = thousand_to_million(metrics.get("debit_card_signed_amount_thousand"))
    if "debit_card_signed_amount_million" in metrics:
        metrics["debit_card_signed_amount_million"] = parse_number(metrics.get("debit_card_signed_amount_million"))

    result["metrics"] = metrics
    result["metrics_units"] = dict(METRIC_UNITS)
    result["metrics_source_units"] = dict(SOURCE_METRIC_UNITS)

    return result


def flatten_result_fields(result: dict[str, Any]) -> dict[str, Any]:
    """
    將子腳本結果補成 update_credit_card_workbook.py 可直接讀的扁平欄位，
    同時保留原本 metrics/source/errors/_runner 結構供除錯與追溯。
    """
    result = normalize_metrics(result)

    metrics = result.get("metrics") if isinstance(result.get("metrics"), dict) else {}
    source = result.get("source") if isinstance(result.get("source"), dict) else {}
    errors = result.get("errors") if isinstance(result.get("errors"), list) else []

    bank_key = str(result.get("bank_key") or "").strip().lower()
    bank_name = str(result.get("bank_name") or result.get("bank") or BANK_NAMES.get(bank_key, "")).strip()

    result["bank_key"] = bank_key or result.get("bank_key")
    result["bank_name"] = bank_name

    # 讓 update_credit_card_workbook.py 的 first_present(...) 可直接取值。
    flattened_metric_keys = [
        "circulating_cards",
        "valid_cards",
        "new_cards_this_month",
        "cancelled_cards_this_month",
        "signed_amount_thousand",
        "signed_amount_million",
        "revolving_balance_thousand",
        "revolving_balance_million",
        "installment_balance_not_yet_due_thousand",
        "installment_balance_not_yet_due_million",
        "cash_advance_amount_thousand",
        "cash_advance_amount_million",
        "overdue_3m_ratio_percent",
        "overdue_6m_ratio_percent",
        "allowance_coverage_ratio_percent",
        "charge_off_amount_this_month_thousand",
        "charge_off_amount_this_month_million",
        "charge_off_amount_ytd_thousand",
        "charge_off_amount_ytd_million",
        "debit_card_signed_amount_thousand",
        "debit_card_signed_amount_million",
    ]
    for key in flattened_metric_keys:
        if key in metrics:
            result[key] = metrics.get(key)

    result["source_type"] = source.get("source_type", result.get("source_type"))
    result["source_url"] = source.get("source_url", result.get("source_url"))
    result["error_count"] = len(errors)

    if errors and not result.get("failure_reason"):
        messages = [str(item.get("message") or "").strip() for item in errors if isinstance(item, dict)]
        messages = [msg for msg in messages if msg]
        if messages:
            result["failure_reason"] = "; ".join(messages)

    return result


def run_bank(bank_key: str, month: str, timeout: int) -> dict[str, Any]:
    script_name = BANK_SCRIPTS[bank_key]
    script_path = BASE_DIR / script_name
    cmd = [sys.executable, str(script_path)]
    if month:
        cmd.extend(["--month", month])

    started_at = datetime.now().isoformat(timespec="seconds")

    if not script_path.exists():
        return flatten_result_fields({
            "bank": BANK_NAMES.get(bank_key, bank_key),
            "bank_key": bank_key,
            "status": "failed",
            "metrics": {},
            "metrics_units": dict(METRIC_UNITS),
            "metrics_source_units": dict(SOURCE_METRIC_UNITS),
            "errors": [{"stage": "runner", "message": f"找不到子腳本：{script_name}"}],
            "notes": "主控腳本找不到對應的銀行子腳本。",
            "_runner": {
                "bank_key": bank_key,
                "script": script_name,
                "returncode": -3,
                "started_at": started_at,
                "finished_at": datetime.now().isoformat(timespec="seconds"),
                "stderr": f"missing script: {script_path}",
            },
        })

    try:
        proc = subprocess.run(
            cmd,
            cwd=BASE_DIR,
            capture_output=True,
            text=False,
            timeout=timeout,
        )
        stdout_text = decode_subprocess_output(proc.stdout)
        stderr_text = decode_subprocess_output(proc.stderr)
        raw = stdout_text.strip() or stderr_text.strip()
        payload = extract_json_from_output(raw)
        payload = flatten_result_fields(payload)
        payload["_runner"] = {
            "bank_key": bank_key,
            "script": script_name,
            "returncode": proc.returncode,
            "started_at": started_at,
            "finished_at": datetime.now().isoformat(timespec="seconds"),
            "stderr": stderr_text.strip(),
        }
        return payload
    except subprocess.TimeoutExpired:
        return flatten_result_fields({
            "bank": BANK_NAMES.get(bank_key, bank_key),
            "bank_key": bank_key,
            "status": "failed",
            "metrics": {},
            "metrics_units": dict(METRIC_UNITS),
            "metrics_source_units": dict(SOURCE_METRIC_UNITS),
            "errors": [{"stage": "runner", "message": f"timeout after {timeout} seconds"}],
            "notes": "主控腳本執行子程序逾時。",
            "_runner": {
                "bank_key": bank_key,
                "script": script_name,
                "returncode": -1,
                "started_at": started_at,
                "finished_at": datetime.now().isoformat(timespec="seconds"),
                "stderr": "timeout",
            },
        })
    except Exception as exc:
        return flatten_result_fields({
            "bank": BANK_NAMES.get(bank_key, bank_key),
            "bank_key": bank_key,
            "status": "failed",
            "metrics": {},
            "metrics_units": dict(METRIC_UNITS),
            "metrics_source_units": dict(SOURCE_METRIC_UNITS),
            "errors": [{"stage": "runner", "message": str(exc)}],
            "notes": "主控腳本無法解析子程序結果。",
            "_runner": {
                "bank_key": bank_key,
                "script": script_name,
                "returncode": -2,
                "started_at": started_at,
                "finished_at": datetime.now().isoformat(timespec="seconds"),
                "stderr": str(exc),
            },
        })


def write_json_if_requested(path_text: str, payload: dict[str, Any]) -> str:
    """若使用者指定 --json-output，將完整 payload 存成 JSON；否則不產生任何檔案。"""
    if not path_text:
        return ""

    path = Path(path_text)
    if not path.is_absolute():
        path = BASE_DIR / path
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return str(path)


def main() -> int:
    configure_utf8_stdio()
    args = parse_args()

    previous_results: list[dict[str, Any]] = []
    retry_mode = bool(args.retry_failed_from)

    if retry_mode:
        previous_results = load_results_json(args.retry_failed_from)
        retry_statuses = resolve_retry_statuses(args.retry_status)
        banks = determine_retry_banks(previous_results, retry_statuses)
        if not banks:
            raise SystemExit(f"前次結果中沒有狀態屬於 {sorted(retry_statuses)} 的銀行可重跑")
    else:
        banks = resolve_banks(args.banks)

    rerun_results = [run_bank(bank, args.month, args.timeout) for bank in banks]

    results = (
        merge_results(previous_results, rerun_results)
        if retry_mode and args.merge_with_previous
        else rerun_results
    )
    results = sort_results(results)

    success_count = sum(1 for item in results if item.get("status") == "success")
    partial_count = sum(1 for item in results if item.get("status") == "partial_success")
    failed_count = sum(1 for item in results if item.get("status") == "failed")

    output_payload: dict[str, Any] = {
        "status": "success",
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "retry_mode": retry_mode,
        "banks": banks,
        "rerun_count": len(rerun_results),
        "output_result_count": len(results),
        "merge_with_previous": bool(retry_mode and args.merge_with_previous),
        "success_count": success_count,
        "partial_success_count": partial_count,
        "failed_count": failed_count,
        "amount_unit_standard": "百萬元",
        "json_output": "",
        "results": results,
    }

    saved_path = write_json_if_requested(args.json_output, output_payload)
    if saved_path:
        output_payload["json_output"] = saved_path
        # 重新寫一次，讓檔案內也包含 json_output 路徑。
        write_json_if_requested(args.json_output, output_payload)

    zh_print(json.dumps(output_payload, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
