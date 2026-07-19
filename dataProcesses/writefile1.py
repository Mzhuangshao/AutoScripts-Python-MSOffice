######################
# 功能: 诊断源数据
# 
# 处理逻辑:
# 1. 对文件内容进行直接读取
# 2. 直接输出前5行数据以进行人工检查
# 
######################
import pandas as pd

def inspect_source_data():
    file_path = 'messagetemp.xlsx'
    try:
        # 读取表格
        df = pd.read_excel(file_path)
        
        print("--- 源数据诊断报告 ---")
        print(f"1. 表格列名: {df.columns.tolist()}")
        print("\n2. 前 5 行原始数据内容:")
        print(df.head(5))
        
        # 检查我们定义的列索引是否越界
        # B是1, C是2, D是3, E是4, F是5, G是6, H是7
        print("\n3. 尝试按位置读取第一行有效数据:")
        first_row = df.iloc[0]
        try:
            print(f"年级(B): {first_row.iloc[1]}")
            print(f"学院(C): {first_row.iloc[2]}")
            print(f"专业(D): {first_row.iloc[3]}")
            print(f"辅导员(E): {first_row.iloc[4]}")
            print(f"电话(F): {first_row.iloc[5]}")
        except Exception as e:
            print(f"读取报错: {e} (这说明列索引可能不对)")

    except Exception as e:
        print(f"无法读取文件: {e}")

if __name__ == "__main__":
    inspect_source_data()