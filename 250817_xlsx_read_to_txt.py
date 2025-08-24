from openpyxl import load_workbook
import yaml

XLSX_FILE = "250806_cell_info2.xlsx"
YAML_FILE = "xlsx_map.yaml"
OUTPUT_TXT = "cell_history.txt"


def read_yaml(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def read_section(ws, section_map: dict) -> dict:
    """엑셀 워크시트에서 특정 섹션(parameter dict)을 읽어 dict 반환"""
    vals = {}
    for key, addr in section_map.items():
        vals[key] = ws[addr].value
    return vals


def read_all_sections(xlsx_path: str, mapping: dict) -> dict:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb[mapping["xlsx_sheet_name"]]  # YAML에서 시트명 가져오기

    all_vals = {}

    # 0. experiment_date / cell_line 먼저 읽기
    header_info = {
        "experiment_date": ws[mapping["experiment_date"]].value,
        "cell_line": ws[mapping["cell_line"]].value,
    }
    all_vals["header"] = header_info

    # 1. 나머지 section 읽기
    for section_name, section in mapping.items():
        if not isinstance(section, dict):
            continue
        if "parameter" not in section:
            continue
        all_vals[section_name] = read_section(ws, section["parameter"])
    return all_vals


def format_sections(all_vals: dict) -> str:
    """txt 파일에 저장할 문자열 구성"""
    blocks = []

    # header 먼저 출력
    header = all_vals.get("header", {})
    blocks.append("# CELL EXPERIMENT INFO")
    blocks.append(f"Experiment date = {header.get('experiment_date', '')}")
    blocks.append(f"Cell line = {header.get('cell_line', '')}")
    blocks.append("")

    # 나머지 섹션 출력
    for section, vals in all_vals.items():
        if section == "header":
            continue
        blocks.append(f"## {section.upper()}")
        for k, v in vals.items():
            blocks.append(f"{k} = {'' if v is None else v}")
        blocks.append("")  # 구분을 위해 공백 줄
    return "\n".join(blocks)


if __name__ == "__main__":
    mapping = read_yaml(YAML_FILE)
    all_vals = read_all_sections(XLSX_FILE, mapping)
    text_block = format_sections(all_vals)

    with open(OUTPUT_TXT, "w", encoding="utf-8") as f:
        f.write(text_block)

    print(f"[+] Saved to {OUTPUT_TXT}")
