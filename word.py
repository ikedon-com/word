import pandas as pd
from docx import Document

# ===== 設定 =====
excel_path = "items.xlsx"
sheet_name = 0
middle_col = "中項目"
small_col = "小項目"

output_word = "機能設計書.docx"

items = [
    "処理概要",
    "処理",
    "外部インターフェイス",
    "機能仕様",
    "画面",
    "データ設計"
]

# ===== Excel読込 =====
df = pd.read_excel(excel_path, sheet_name=sheet_name)

# ===== Word作成（テンプレート使用推奨）=====
# ※ 見出し1〜3に「1 → 1.1 → 1.1.1」を設定した template.docx
doc = Document("template.docx")

# --- 1章・2章 ---
doc.add_heading("機能概要", level=1)
doc.add_paragraph("")

doc.add_heading("機能一覧", level=1)
doc.add_paragraph("")

# --- 3章以降 ---
for middle, group in df.groupby(middle_col):
    # 中項目（章）
    doc.add_heading(middle, level=1)

    for small in group[small_col]:
        # 小項目（節）
        doc.add_heading(small, level=2)

        # 項
        for item in items:
            doc.add_heading(item, level=3)
            doc.add_paragraph("")  # 本文用

# ===== 保存 =====
doc.save(output_word)
print("Word作成完了")
