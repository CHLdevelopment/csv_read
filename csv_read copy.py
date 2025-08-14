import pandas as pd

df = pd.read_csv("cell_culture_parameters_template.xlsx", encoding="cp949")
print(df["parameter_name"])