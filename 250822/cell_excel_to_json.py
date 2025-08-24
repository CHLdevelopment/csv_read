# filename: excel_to_json.py

import os, re, json, argparse
import openpyxl
import yaml
from datetime import datetime

# -------------------- 유틸 --------------------
def here(*paths):
    return os.path.join(os.path.dirname(__file__), *paths)

NUM_RANGE_RE = re.compile(r"^\s*(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s*$")
GE_RE        = re.compile(r"^\s*(>=|<=|>|<)\s*(\d+(?:\.\d+)?)\s*$")
RATIO_RE     = re.compile(r"^\s*\d+\s*:\s*\d+\s*$")

def to_number_if_possible(s):
    if s is None: return None
    if isinstance(s, (int, float)): return s
    txt = str(s).strip()
    if txt == "": return None
    if RATIO_RE.match(txt):  # 비율은 그대로
        return txt.replace(" ", "")
    try:
        if "." in txt: return float(txt)
        return int(txt)
    except Exception:
        return txt

def strip_patterns(val, patterns):
    if val is None: return None
    s = str(val)
    for p in patterns or []:
        s = s.replace(p, "")
    return s.strip()

def normalize_ratio(val, keep_regex):
    if val is None: return None
    m = re.search(keep_regex, str(val))
    return m.group(0).replace(" ", "") if m else val

def parse_range_if_any(text):
    if text is None: return None
    s = str(text).strip()
    m = NUM_RANGE_RE.match(s)
    if m:
        a = float(m.group(1)); b = float(m.group(2))
        return {"min": int(a) if a.is_integer() else a,
                "max": int(b) if b.is_integer() else b}
    m2 = GE_RE.match(s)
    if m2:
        v = float(m2.group(2))
        v = int(v) if v.is_integer() else v
        return {"op": m2.group(1), "value": v}
    return None

def dot_set(d, path, value):
    cur = d
    keys = path.split(".")
    for k in keys[:-1]:
        cur = cur.setdefault(k, {})
    cur[keys[-1]] = value


# -------------------- 클래스 --------------------
class ExcelToJsonConverter:
    def __init__(self, mapping_file, target_key):
        with open(mapping_file, "r", encoding="utf-8") as f:
            self.MAP = yaml.safe_load(f)

        self.excel_path = self.MAP.get("excel_file")
        if not os.path.isabs(self.excel_path):
            self.excel_path = here(self.excel_path)

        self.target = self.MAP["targets"][target_key]
        self.sheet_name = self.target["sheet"]

        self.wb = openpyxl.load_workbook(self.excel_path, data_only=True)
        self.ws = self.wb[self.sheet_name]

    def convert(self):
        result = {}
        # ---- meta_cells ----
        meta = {}
        for key, addr in self.target.get("meta_cells", {}).items():
            meta[key] = self.ws[addr].value
        if meta: result["meta"] = meta

        # ---- table_lookup ----
        tl = self.target["table_lookup"]
        raw_values = {}
        for r in range(tl["search_rows"]["start"], tl["search_rows"]["end"] + 1):
            pname = self.ws[f"{tl['param_col']}{r}"].value
            if pname in tl["param_map"]:
                dotted_key = tl["param_map"][pname]
                raw_val = self.ws[f"{tl['value_col']}{r}"].value
                raw_values[dotted_key] = raw_val

        # ---- postprocess ----
        pp = self.target.get("postprocess", {})
        for rule in pp.get("strip_units", []):
            k, patterns = rule["key"], rule.get("patterns", [])
            if k in raw_values:
                raw_values[k] = strip_patterns(raw_values[k], patterns)

        for rule in pp.get("normalize_ratio", []):
            k, regex = rule["key"], rule.get("keep_pattern", "")
            if k in raw_values:
                raw_values[k] = normalize_ratio(raw_values[k], regex)

        # ---- 단위 + 숫자/범위 변환 ----
        units_map = self.target.get("param_units", {})
        for dotted_key, raw in raw_values.items():
            unit = units_map.get(dotted_key, None)
            rng = parse_range_if_any(raw)
            if rng is not None:
                if unit: rng["unit"] = unit
                dot_set(result, dotted_key, rng)
                continue
            val = to_number_if_possible(raw)
            if unit is not None:
                dot_set(result, dotted_key, {"value": val, "unit": unit})
            else:
                dot_set(result, dotted_key, val)

        return result

    def save(self, result, out_dir="."):
        # B1 셀에서 날짜 불러오기
        date_val = self.ws["B1"].value
        # 문자열로 변환 후 날짜 파싱 시도
        date_str = str(date_val).strip()

        # "25.08.13" 같은 형식 → 2025-08-13 변환
        for fmt in ["%y.%m.%d", "%Y.%m.%d", "%Y-%m-%d", "%y-%m-%d"]:
            try:
                dt = datetime.strptime(date_str, fmt)
                break
            except Exception:
                dt = None
        if dt:
            date_str = dt.strftime("%Y%m%d")   # YYYY_MM_DD 형식
        else:
            # 파싱 실패 시 안전하게 특수문자 제거
            date_str = date_str.replace(".", "_").replace("/", "_").replace(" ", "_")

        # 파일명: YYYY_MM_DD_sheetname.json
        fname = f"{date_str}_{self.sheet_name}.json"
        out_path = os.path.join(out_dir, fname)

        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)

        print(f"✅ JSON 저장 완료: {out_path}")



# -------------------- CLI --------------------
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="엑셀 → JSON 변환기")
    parser.add_argument("--mapping", default=here("cell_excel_mapping.yaml"), help="매핑 YAML 경로")
    parser.add_argument("--target", default="cell_history_event", help="targets 안의 키 이름")
    parser.add_argument("--outdir", default=".", help="출력 디렉토리")
    args = parser.parse_args()

    conv = ExcelToJsonConverter(args.mapping, args.target)
    result = conv.convert()
    conv.save(result, args.outdir)
