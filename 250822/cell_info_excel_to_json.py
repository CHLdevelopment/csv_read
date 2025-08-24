# filename: excel_to_json_cell_info.py
# 사용법(동일 폴더라면):
#   python excel_to_json_cell_info.py
# 다른 경로라면:
#   python excel_to_json_cell_info.py --mapping path/to/cell_info_mapping.yaml --out cell_info_profile.json

import os, re, json, argparse
import openpyxl
import yaml

# -------------------- 경로 유틸 --------------------
def here(*paths):
    return os.path.join(os.path.dirname(__file__), *paths)

# -------------------- 딕셔너리 dot-path 접근 --------------------
def dot_get(d, path):
    cur = d
    for k in path.split("."):
        if not isinstance(cur, dict) or k not in cur:
            return None
        cur = cur[k]
    return cur

def dot_set(d, path, value):
    cur = d
    keys = path.split(".")
    for k in keys[:-1]:
        cur = cur.setdefault(k, {})
    cur[keys[-1]] = value

# -------------------- 전처리/형변환 --------------------
NUM_RANGE_RE = re.compile(r"^\s*(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s*$")
GE_RE        = re.compile(r"^\s*(>=|<=|>|<)\s*(\d+(?:\.\d+)?)\s*$")
RATIO_RE     = re.compile(r"^\s*\d+\s*:\s*\d+\s*$")

def to_number_if_possible(s):
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return s
    txt = str(s).strip()
    if txt == "":
        return None
    # 비율 문자열 1:1 등은 숫자로 바꾸지 않음
    if RATIO_RE.match(txt):
        return txt.replace(" ", "")
    try:
        if "." in txt:
            return float(txt)
        return int(txt)
    except Exception:
        return txt

def strip_patterns(val, patterns):
    if val is None:
        return None
    s = str(val)
    for p in patterns or []:
        s = s.replace(p, "")
    return s.strip()

def normalize_ratio(val, keep_regex):
    if val is None:
        return None
    m = re.search(keep_regex, str(val))
    return m.group(0).replace(" ", "") if m else val

def parse_range_if_any(text):
    """'10-30' → {'min':10,'max':30} / '>=85' → {'op':'>=','value':85} / 아니면 None"""
    if text is None:
        return None
    s = str(text).strip()
    m = NUM_RANGE_RE.match(s)
    if m:
        a = float(m.group(1)); b = float(m.group(2))
        return {"min": (int(a) if a.is_integer() else a),
                "max": (int(b) if b.is_integer() else b)}
    m2 = GE_RE.match(s)
    if m2:
        v = float(m2.group(2))
        v = int(v) if v.is_integer() else v
        return {"op": m2.group(1), "value": v}
    return None

# -------------------- 변환기 --------------------
def convert(mapping_path, out_path):
    # 매핑 로드
    with open(mapping_path, "r", encoding="utf-8") as f:
        MAP = yaml.safe_load(f)

    excel_path = MAP.get("excel_file")
    if not os.path.isabs(excel_path):
        excel_path = here(excel_path)

    target = MAP["targets"]["cell_history_event"]
    sheet_name = target["sheet"]

    # 엑셀 로드
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb[sheet_name]

    result = {}

    # ---- 상단 메타 셀 읽기 ----
    meta = {}
    for key, addr in target.get("meta_cells", {}).items():
        meta[key] = ws[addr].value
    if meta:
        result["meta"] = meta

    # ---- 표 스캔: parameter_name(A열) → value(C열) ----
    tl = target["table_lookup"]
    param_col = tl["param_col"]; value_col = tl["value_col"]
    start = tl["search_rows"]["start"]; end = tl["search_rows"]["end"]
    pmap = tl["param_map"]

    raw_values = {}  # dotted_key -> raw string
    for r in range(start, end + 1):
        pname = ws[f"{param_col}{r}"].value
        if pname in pmap:
            dotted_key = pmap[pname]
            raw_val = ws[f"{value_col}{r}"].value
            raw_values[dotted_key] = raw_val

    # ---- postprocess 규칙 적용(단위 제거/정규화 등) ----
    pp = target.get("postprocess", {})
    # 1) strip_units
    for rule in pp.get("strip_units", []):
        key = rule["key"]; patterns = rule.get("patterns", [])
        if key in raw_values:
            raw_values[key] = strip_patterns(raw_values[key], patterns)
    # 2) normalize_ratio
    for rule in pp.get("normalize_ratio", []):
        key = rule["key"]; regex = rule.get("keep_pattern", "")
        if key in raw_values:
            raw_values[key] = normalize_ratio(raw_values[key], regex)

    # ---- 단위 부착 + 범위 파싱 + 숫자 변환 ----
    units_map = target.get("param_units", {})
    for dotted_key, raw in raw_values.items():
        unit = units_map.get(dotted_key, None)
        # 범위 문자열(10-30, >=85 등) 파싱 시도
        rng = parse_range_if_any(raw)
        if rng is not None:
            if unit:
                rng["unit"] = unit
            dot_set(result, dotted_key, rng)
            continue

        # 일반 값
        val = to_number_if_possible(raw)
        if unit is not None:
            dot_set(result, dotted_key, {"value": val, "unit": unit})
        else:
            dot_set(result, dotted_key, val)

    # ---- JSON 저장 ----
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"✅ JSON 생성 완료: {out_path}")

# -------------------- CLI --------------------
# if __name__ == "__main__":
#     parser = argparse.ArgumentParser(description="cell_info 엑셀 → JSON 변환기")
#     parser.add_argument("--mapping", default=here("cell_info_mapping.yaml"),
#                         help="매핑 YAML 경로")
#     parser.add_argument("--out", default=here("cell_info_profile.json"),
#                         help="출력 JSON 경로")
#     args = parser.parse_args()

#     convert(args.mapping, args.out)

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="cell_info 엑셀 → JSON 변환기")
    parser.add_argument("--mapping", default=here("cell_history_mapping.yaml"),
                        help="매핑 YAML 경로")
    parser.add_argument("--out", default=here("cell_history_profile.json"),
                        help="출력 JSON 경로")
    args = parser.parse_args()

    convert(args.mapping, args.out)
