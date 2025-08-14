from openpyxl import load_workbook

# 엑셀 파일 열기
wb = load_workbook("cell_info.xlsx")

# 정확한 시트 이름 사용
ws = wb["Sheet1"]  # ← 이름 오타 없이 정확하게!

# 셀 접근 예시
print(ws["B2"].value)
