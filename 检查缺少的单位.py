import os
import sys
import pandas as pd
import re
import time

def pause_if_exe():
    """只有在打包成exe时才暂停，避免 input() 报错"""
    if getattr(sys, 'frozen', False):
        time.sleep(3)   # 停留 3 秒，便于查看结果

def clean_name(name):
    """清理文件名，去除扩展名和符号"""
    name = os.path.splitext(name)[0]
    name = re.sub(r'[_\-\s（）()【】\[\]、,，。\.]+', '', name)
    return name

def main():
    # === 自动识别运行目录（兼容 .py 和 .exe）===
    if getattr(sys, 'frozen', False):
        folder = os.path.dirname(sys.executable)
    else:
        folder = os.path.dirname(os.path.abspath(__file__))

    print(f"📂 当前检测目录：{folder}")

    # === 读取该文件夹中所有Excel文件 ===
    files = [f for f in os.listdir(folder) if f.lower().endswith(('.xls', '.xlsx'))]

    if not files:
        print("❌ 当前目录下未找到任何Excel文件！")
        pause_if_exe()
        return

    # === 找到“单位名称”文件 ===
    name_file = None
    for f in files:
        if "单位名称" in f:
            name_file = f
            break

    if not name_file:
        print("❌ 未找到包含‘单位名称’字样的Excel文件！")
        pause_if_exe()
        return

    # === 读取单位名称文件 ===
    try:
        df_names = pd.read_excel(os.path.join(folder, name_file))
    except Exception as e:
        print(f"❌ 无法读取‘{name_file}’，请确认文件未被占用。\n错误信息：{e}")
        pause_if_exe()
        return

    # === 自动检测包含“单位”的列 ===
    col_name = None
    for c in df_names.columns:
        if "单位" in str(c):
            col_name = c
            break

    if not col_name:
        print("❌ 在文件中未找到包含‘单位’字样的列，请检查‘单位名称.xlsx’表头。")
        pause_if_exe()
        return

    unit_names = [str(x).strip() for x in df_names[col_name].dropna()]
    print(f"✅ 从 {name_file} 读取到 {len(unit_names)} 个单位名称。")

    # === 处理其他文件名 ===
    other_files = [f for f in files if f != name_file]
    cleaned_files = [clean_name(f) for f in other_files]

    missing_units = []
    matched_units = []

    # === 模糊匹配 ===
    for unit in unit_names:
        unit_clean = clean_name(unit)
        found = False

        for f in cleaned_files:
            if unit_clean in f:
                found = True
                matched_units.append((unit, f))
                break

        if not found:
            missing_units.append(unit)

    # === 输出结果 ===
    print("\n🧾 检查结果：")
    if missing_units:
        print(f"❗ 共发现 {len(missing_units)} 个单位缺少对应文件：")
        for u in missing_units:
            print(" -", u)
        result_path = os.path.join(folder, "缺少单位.xlsx")
        pd.DataFrame({'缺少单位': missing_units}).to_excel(result_path, index=False)
        print(f"\n📁 已生成文件：{result_path}")
    else:
        print("✅ 所有单位文件都已存在！")

    pause_if_exe()

if __name__ == "__main__":
    main()
