from openpyxl import load_workbook
import yaml
from datetime import datetime


XLSX_FILE = "20250817_cell_info2.xlsx"
MAP_FILE  = "xlsx_map.yaml"


def read_yaml_map(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def read_cells_by_map(xlsx_path: str, mapping: dict) -> dict:
    wb = load_workbook(xlsx_path, data_only=True)  # 수식 결과값 사용
    ci = mapping["cell_information"]
    ws = wb[ci["parameter"]]

    vals = {}
    for key, addr in ci["parameter"].items():
        vals[key] = ws[addr].value

    return vals


def to_str(v):
    # None 방지 및 타입 정리
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    return str(v)


def build_variable_block(vals: dict) -> str:
    """요청하신 형태의 변수 정의 블록(# CELL LINE INFORMATION ...)"""
    return (
        "# CELL LINE INFORMATION\n"
        f'cell_line = "{to_str(vals.get("cell_line"))}"\n'
        f'origin = "{to_str(vals.get("origin"))}"\n'
        f'cellular_morphology = "{to_str(vals.get("cellular_morphology"))}"\n'
        f'culture_type = "{to_str(vals.get("culture_type"))}"\n'
        f'passage_number = {to_str(vals.get("passage_number"))}\n'
        f'last_passage_date = "{to_str(vals.get("last_passage_date"))}"\n'
        f'cell_shape = "{to_str(vals.get("cell_shape"))}"\n'
        f'growth_characteristics = "{to_str(vals.get("growth_characteristics"))}"\n'
        f'application = "{to_str(vals.get("application"))}"'
    )


def build_natural_prompt(vals: dict) -> str:
    """자연어 프롬프트(원하면 추가로 사용)"""
    return (
        f'Cell line: {to_str(vals.get("cell_line"))}\n'
        f'Origin: {to_str(vals.get("origin"))}\n'
        f'Cellular morphology: {to_str(vals.get("cellular_morphology"))}\n'
        f'Culture type: {to_str(vals.get("culture_type"))}\n'
        f'Passage number: {to_str(vals.get("passage_number"))}\n'
        f'Last passage date: {to_str(vals.get("last_passage_date"))}\n'
        f'Cell shape: {to_str(vals.get("cell_shape"))}\n'
        f'Growth characteristics: {to_str(vals.get("growth_characteristics"))}\n'
        f'Application: {to_str(vals.get("application"))}'
    )


if __name__ == "__main__":
    mapping = read_yaml_map(MAP_FILE)
    values  = read_cells_by_map(XLSX_FILE, mapping)

    # ① 변수 정의 블록(요청하신 포맷)
    var_block = build_variable_block(values)
    print(var_block)

    # ② 자연어 요약 프롬프트(선택)
    print("\n\n--- Natural prompt ---\n")
    print(build_natural_prompt(values))
