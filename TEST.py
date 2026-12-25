import pandas as pd

file_a = r"C:\myProject\HapXell\파워쿼리\TST\(취합)원본-ExcelMerge_1048576x10(자료_1).csv"  # 첫 번째 파일 경로
file_b = r"C:\myProject\HapXell\파워쿼리\TST\멀티프로세스사용전_(취합)원본-ExcelMerge_1048576x10(자료_1).csv"  # 두 번째 파일 경로

df_a = pd.read_csv(file_a, dtype=str).fillna("")
df_b = pd.read_csv(file_b, dtype=str).fillna("")

print(f"행/열 크기 -> A: {df_a.shape}, B: {df_b.shape}")
print(f"A에만 있는 열: {list(set(df_a.columns) - set(df_b.columns))}")
print(f"B에만 있는 열: {list(set(df_b.columns) - set(df_a.columns))}")

common_cols = [c for c in df_a.columns if c in df_b.columns]
if len(df_a) == len(df_b):
    diff_counts = (df_a[common_cols] != df_b[common_cols]).sum()
    print("\n열별 다른 값 개수:")
    print(diff_counts[diff_counts > 0])
else:
    print("\n행 개수가 달라 행 단위 비교를 위해 Key 열 지정이 필요합니다.")