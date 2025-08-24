# pip install openpyxl pyyaml
import openpyxl, yaml, re

def load_mapping(path="./cell_history_mapping.yaml"):
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)

def clean_value(val, patterns=None):
    """단위/문자 제거"""
    if val is None:
        return None
    s = str(val).strip()
    if not patterns:
        return s
    for p in patterns:
        s = s.replace(p, "")
    return s.strip()

def extract_ratio(s):
    """비율 문자열에서 숫자:숫자 패턴만 추출"""
    if not s:
        return s
    m = re.search(r"(\d+\s*:\s*\d+)", str(s))
    if m:
        return m.group(1).replace(" ", "")
    return s

def convert_excel_to_yaml(mapping_file="cell_history_mapping.yaml", out_file="cell_history_event.yaml"):
    MAP = load_mapping(mapping_file)
    target = MAP["targets"]["cell_history_event"]

    # 엑셀 열기
    wb = openpyxl.load_workbook(MAP["excel_file"], data_only=True)
    ws = wb[target["sheet"]]

    result = {}

    # ---- meta_cells ----
    meta = {}
    for key, cell in target["meta_cells"].items():
        meta[key] = ws[cell].value
    result["meta"] = meta

    # ---- table_lookup ----
    tl = target["table_lookup"]
    start, end = tl["search_rows"]["start"], tl["search_rows"]["end"]
    param_map = tl["param_map"]

    values = {}
    for r in range(start, end + 1):
        pname = ws[f"{tl['param_col']}{r}"].value
        if pname in param_map:
            key = param_map[pname]
            raw_val = ws[f"{tl['value_col']}{r}"].value
            values[key] = raw_val
    result["values"] = values

    # ---- postprocess ----
    if "postprocess" in target:
        pp = target["postprocess"]

        # 단위 제거
        if "strip_units" in pp:
            for rule in pp["strip_units"]:
                k = rule["key"]
                if k in result["values"]:
                    result["values"][k] = clean_value(result["values"][k], rule["patterns"])

        # 비율 정규화
        if "normalize_ratio" in pp:
            for rule in pp["normalize_ratio"]:
                k = rule["key"]
                if k in result["values"]:
                    result["values"][k] = extract_ratio(result["values"][k])

    # ---- YAML 저장 ----
    with open(out_file, "w", encoding="utf-8") as f:
        yaml.safe_dump(result, f, allow_unicode=True, sort_keys=False)

    print(f"✅ 변환 완료: {out_file}")

if __name__ == "__main__":
    convert_excel_to_yaml()
