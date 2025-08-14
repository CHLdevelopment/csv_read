import pandas as pd

file_path = "cell_culture_parameters_template.xlsx"


# 1. 시트 이름을 지정하지 않으면 첫 번째 시트를 자동으로 읽습니다
df = pd.read_excel(file_path, engine="openpyxl")

# 2. 출력 확인
print(df.head())  # 상위 5개 행
print(df["parameter_name"])
from openpyxl import load_workbook

wb = load_workbook("cell_culture_parameters_template.xlsx", read_only=True)
print(wb.sheetnames)  # 시트 이름 리스트 출력