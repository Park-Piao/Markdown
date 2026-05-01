import os
import subprocess
import pandas as pd
import pymupdf4llm
import fitz  # PyMuPDF

INPUT_DIR = "./docs"
OUTPUT_DIR = "./markdown"
os.makedirs(OUTPUT_DIR, exist_ok=True)

success, failed = [], []


def convert_word(path, out):
    subprocess.run(
        ["pandoc", path, "-o", out],
        check=True,
        capture_output=True
    )


def convert_excel(path, out):
    xl = pd.ExcelFile(path)
    parts = []

    for sheet in xl.sheet_names:
        df = xl.parse(sheet)
        if df.empty:
            continue
        parts.append(f"## {sheet}\n")
        parts.append(df.to_markdown(index=False))
        parts.append("\n")

    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(parts))


def is_scanned_pdf(path, check_pages=3):
    """简单判断是否为扫描版：前几页没有可提取文字则视为扫描版"""
    doc = fitz.open(path)
    for i, page in enumerate(doc):
        if i >= check_pages:
            break
        if page.get_text().strip():
            return False
    return True


def convert_pdf(path, out):
    if is_scanned_pdf(path):
        # 扫描版：尝试用 pymupdf4llm（效果有限，提示用户）
        print(f"  ⚠️  疑似扫描版 PDF，转换质量可能较差: {os.path.basename(path)}")

    md = pymupdf4llm.to_markdown(path)
    with open(out, "w", encoding="utf-8") as f:
        f.write(md)


# 主循环
files = os.listdir(INPUT_DIR)
if not files:
    print(f"⚠️  {INPUT_DIR} 目录为空，请把文档放进去再运行")
    exit()

print(f"📂 发现 {len(files)} 个文件，开始转换...\n")

for file in files:
    name, ext = os.path.splitext(file)
    ext = ext.lower()
    path = os.path.join(INPUT_DIR, file)
    out = os.path.join(OUTPUT_DIR, f"{name}.md")

    try:
        if ext == ".docx":
            convert_word(path, out)
            print(f"✅ Word  → {name}.md")
            success.append(file)

        elif ext in (".xlsx", ".xls"):
            convert_excel(path, out)
            print(f"✅ Excel → {name}.md")
            success.append(file)

        elif ext == ".pdf":
            convert_pdf(path, out)
            print(f"✅ PDF   → {name}.md")
            success.append(file)

        else:
            print(f"⏭️  跳过 (不支持的格式): {file}")

    except Exception as e:
        print(f"❌ 失败: {file} — {e}")
        failed.append(file)

# 汇总
print(f"\n{'='*40}")
print(f"✅ 成功: {len(success)} 个")
if failed:
    print(f"❌ 失败: {len(failed)} 个 → {', '.join(failed)}")
print(f"📁 输出目录: {OUTPUT_DIR}")
