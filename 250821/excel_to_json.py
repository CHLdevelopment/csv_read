# pip install openpyxl pyyaml
import os, re, json
import openpyxl, yaml

def here(*paths):
    return os.path.join(os.path.dirname(__file__), *paths)

def load_mapping(path):
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)

def clean_value(val, patterns=None):
    if val is None:
        return None
    s = str(val).strip()
    if not patterns:
        return s
    for p in patterns:
        s = s.replace(p, "")
    return s.strip()

def to_number_if_possible(s):
    if s is None:
        return None
    txt = str(s).strip()
    # 1:4 같은 비율은 숫자 변환하지 않음
    if re.match(r"^\d+\s*:\s*\d+$", txt):
        return txt.replace(" ", "")
    # 숫자 시도
    try:
        if "." in txt:
            return float(txt)
        return int(txt)
    except Exception:
        return txt

def extract_ratio(s):
    if not s:
        return s
    m = re.search(r"(\d+\s*:\s*\d+)", str(s))
    return m.group(1).replace(" ", "") if m else s

def convert_excel_to_json(mapping_file="cell_history_mapping.yaml",
                          out_file="cell_history_event.json"):
    MAP = load_mapping(mapping_file)
    target = MAP["targets"]["cell_history_event"]

    excel_path = MAP.get("excel_file")
    if not os.path.isabs(excel_path):
        excel_path = here(excel_path)

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb[target["sheet"]]

    result = {"meta": {}, "values": {}}

    # --- meta ---
    for key, cell in target["meta_cells"].items():
        result["meta"][key] = ws[cell].value

    # --- table lookup ---
    tl = target["table_lookup"]
    param_map = tl["param_map"]
    values_raw = {}

    for r in range(tl["search_rows"]["start"], tl["search_rows"]["end"] + 1):
        pname = ws[f"{tl['param_col']}{r}"].value
        if pname in param_map:
            key = param_map[pname]
            raw = ws[f"{tl['value_col']}{r}"].value
            values_raw[key] = raw

    # --- postprocess: strip units & ratio normalization ---
    if "postprocess" in target:
        pp = target["postprocess"]
        if "strip_units" in pp:
            for rule in pp["strip_units"]:
                k = rule["key"]
                if k in values_raw:
                    values_raw[k] = clean_value(values_raw[k], rule["patterns"])
        if "normalize_ratio" in pp:
            for rule in pp["normalize_ratio"]:
                k = rule["key"]
                if k in values_raw:
                    values_raw[k] = extract_ratio(values_raw[k])

    # --- attach unit + cast number ---
    units = target.get("param_units", {})
    for key, raw in values_raw.items():
        unit = units.get(key)
        val = to_number_if_possible(raw)
        # 구조: {"value": <값>, "unit": <단위 or null>}
        result["values"][key] = {"value": val, "unit": unit}

    # --- JSON 저장 ---
    if not os.path.isabs(out_file):
        out_file = here(out_file)
    with open(out_file, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"✅ JSON 생성 완료: {out_file}")

if __name__ == "__main__":
    # 현재 스크립트와 같은 폴더의 매핑 파일을 기본으로 사용
    convert_excel_to_json(
        mapping_file=here("cell_info_mapping.yaml"),
        out_file=here("cell_info_event.json"),
    )
