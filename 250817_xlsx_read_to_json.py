# excel_to_json.py
from openpyxl import load_workbook
import yaml, json, re
from typing import Dict, Any, Optional, Tuple

XLSX_FILE   = "250806_cell_info2.xlsx"
YAML_FILE   = "xlsx_map.yaml"
OUTPUT_JSON = "cell_history.json"
OUTPUT_JSONL= "cell_history.jsonl"

# ---------------------- 유틸 ----------------------
def to_snake(s: str) -> str:
    s = s.strip()
    s = s.replace("—", "-").replace("–", "-")
    s = s.replace(" ", "_").replace("-", "_").replace("/", "_")
    s = s.replace("(", "").replace(")", "")
    s = re.sub(r"[^0-9a-zA-Z_]+", "_", s)
    s = re.sub(r"_+", "_", s)
    return s.lower().strip("_")

KEY_ALIASES = {
    # 필요 시 지속 확장
    "fbs_concentration": "fbs_percent",
    "antibiotic_concentration": "antibiotic_percent",
    "culture_temperature": "temperature_c",
    "co₂_concentration": "co2_percent",             # 스케일 불명: 값만 숫자화, 단위 미확정(확실하지 않음)
    "incubator_humidity": "humidity_percent",
    "medium_volume": "medium_volume_ml",
    "pbs_volume": "pbs_volume_ml",
    "trypsin_volume": "trypsin_volume_ml",
    "neutralizing_medium_volum": "neutralizing_medium_ml",  # 원문 오타 보정
    "media_volume": "media_volume_ml",
    "trypsin_duration": "trypsin_duration_min",
    "centrifuge_time": "centrifuge_time_s",
}

def normalize_key(key: str) -> str:
    k = to_snake(key)
    return KEY_ALIASES.get(k, k)

UNIT_PATTERNS = [
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*count\s*$", re.I), "count"),  # 🔹 추가
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*%\s*$"), "%"),
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*ml\s*$", re.I), "ml"),
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*min\s*$", re.I), "min"),
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*sec\s*$", re.I), "sec"),
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*s\s*$", re.I), "sec"),
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*℃\s*$"), "c"),
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*c\s*$", re.I), "c"),
    (re.compile(r"^\s*([≥≤><=])?\s*([0-9]+(?:\.[0-9]+)?)\s*$"), None),
]

def parse_numeric_value(raw: str) -> Tuple[Optional[str], Optional[float], Optional[str]]:
    """비교기호/숫자/단위를 추출. 해석 불가 시 (None,None,None)"""
    if raw is None:
        return (None, None, None)
    txt = str(raw).strip()
    txt = txt.replace(">=", "≥").replace("<=", "≤")
    txt = re.sub(r"\s+", " ", txt)
    # 괄호 앞부분 우선
    candidate = txt.split("(")[0].strip()
    # ratio면 패스
    if re.search(r"\d+\s*:\s*\d+", candidate):
        return (None, None, None)
    for pattern, unit in UNIT_PATTERNS:
        m = pattern.match(candidate)
        if m:
            comp = m.group(1)
            val_str = m.group(2)
            val = float(val_str) if val_str is not None else None
            return (comp, val, unit)
    return (None, None, None)

def shape_value(key: str, val) -> Any:
    """값을 구조화. 숫자/단위 분리 가능하면 dict로, 아니면 원문."""
    if val is None:
        return None
    s = str(val).strip()
    # 비율은 문자열 유지
    if re.search(r"\d+\s*:\s*\d+", s):
        return s
    # 숫자/단위 파싱 시도
    comp, num, unit = parse_numeric_value(s)
    if num is not None:
        out = {"value": num, "raw": s}
        if unit: out["unit"] = unit
        if comp: out["comparator"] = comp
        return out
    # 숫자만인 경우
    try:
        f = float(s)
        return {"value": f, "raw": s}
    except:
        pass
    return s

# ---------------------- 변환 로직 ----------------------
def read_yaml_map(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)

def extract_cell(ws, addr: str):
    return ws[addr].value if addr else None

def read_sections_by_mapping(ws, mapping: dict) -> Dict[str, Any]:
    result: Dict[str, Any] = {}

    # 0) 헤더(실험 메타)
    exp_date_addr = mapping.get("experiment_date")
    cell_line_addr = mapping.get("cell_line")
    experiment_info = {
        "experiment_date": extract_cell(ws, exp_date_addr),
        "cell_line": extract_cell(ws, cell_line_addr),
    }
    result["experiment_info"] = experiment_info

    # 1) 섹션들
    for section_name, section in mapping.items():
        if not isinstance(section, dict):
            continue
        param = section.get("parameter")
        if not isinstance(param, dict):
            continue
        section_out = {}
        for k, addr in param.items():
            key_norm = normalize_key(k)
            val_raw = extract_cell(ws, addr)
            section_out[key_norm] = shape_value(key_norm, val_raw)
        result[to_snake(section_name)] = section_out

    return result

def excel_to_json(xlsx_path: str, yaml_path: str) -> Dict[str, Any]:
    mapping = read_yaml_map(yaml_path)
    sheet_name = mapping["xlsx_sheet_name"]
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet_name]
    data = read_sections_by_mapping(ws, mapping)
    return data

# ---------------------- 실행 ----------------------
if __name__ == "__main__":
    data = excel_to_json(XLSX_FILE, YAML_FILE)

    # JSON (pretty)
    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"[+] Saved: {OUTPUT_JSON}")

    # JSONL (한 줄)
    with open(OUTPUT_JSONL, "w", encoding="utf-8") as f:
        f.write(json.dumps(data, ensure_ascii=False) + "\n")
    print(f"[+] Saved: {OUTPUT_JSONL}")
