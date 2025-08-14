from openpyxl import load_workbook
import yaml


xlxs_file_name = "cell_info.xlsx"
xlxs_map_file_name = "xlsx_map.yaml"


# YAML 로드
with open(xlxs_map_file_name, "r", encoding="utf-8") as f:
    cfg = yaml.safe_load(f)

sheet_name = cfg["xlsx_sheet_name"]
addr_map = cfg["cell_information"]["parameter"]  # ← 여기(dict)를 순회

# 엑셀 열기
wb = load_workbook(xlxs_file_name, data_only=True)
if sheet_name not in wb.sheetnames:
    raise KeyError(f"시트 '{sheet_name}' 없음. 실제 시트들: {wb.sheetnames}")
ws = wb[sheet_name]

# 결과를 문자열로 모아서 저장
lines = []
for key, addr in addr_map.items():
    value = ws[addr].value
    line = f"{key} = {value}"
    print(line)
    lines.append(line)

# txt 파일로 저장
output_file = "cell_info_output.txt"
with open(output_file, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))

print(f"\n저장 완료: {output_file}")