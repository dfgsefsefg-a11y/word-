import re
from tkinter import Tk, filedialog, simpledialog
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
import os

# 用于将 .doc 转换为 .docx（仅 Windows）
def convert_doc_to_docx(doc_path):
    try:
        import win32com.client as win32
    except ImportError:
        print("⚠ pywin32 未安装，无法转换 .doc 文件")
        return None

    word = win32.Dispatch("Word.Application")
    word.Visible = False

    docx_path = doc_path + "x"  # xxx.doc  →  xxx.docx

    try:
        doc = word.Documents.Open(doc_path)
        doc.SaveAs(docx_path, FileFormat=16)  # 16 = wdFormatDocumentDefault (.docx)
        doc.Close()
        print(f"✔ 已转换为 docx：{docx_path}")
    except Exception as e:
        print(f"❌ 转换失败：{e}")
        docx_path = None
    finally:
        word.Quit()

    return docx_path


def set_font_for_english(paragraph, font_name, font_size=None):
    for run in paragraph.runs:
        text = run.text
        if re.search(r'[A-Za-z0-9]', text):
            run.font.name = font_name
            rFonts = run._element.rPr.rFonts
            rFonts.set(qn('w:ascii'), font_name)
            rFonts.set(qn('w:hAnsi'), font_name)
            rFonts.set(qn('w:cs'), font_name)
            rFonts.set(qn('w:eastAsia'), font_name)

            if font_size:
                run.font.size = Pt(font_size)


def process_docx(input_path, font_name, font_size=None):
    print(f"正在处理：{input_path}")

    doc = Document(input_path)

    for para in doc.paragraphs:
        set_font_for_english(para, font_name, font_size)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    set_font_for_english(para, font_name, font_size)

    folder, name = os.path.split(input_path)
    output_path = os.path.join(folder, f"修改后_{name}")
    doc.save(output_path)

    print(f"✔ 已完成：{output_path}")


def main():
    Tk().withdraw()

    file_path = filedialog.askopenfilename(
        title="选择需要修改的 Word 文件 (.doc 或 .docx)",
        filetypes=[("Word 文件", "*.doc;*.docx")]
    )

    if not file_path:
        print("未选择文件，程序已退出。")
        return

    # 如果是 .doc 则先转换为 .docx
    if file_path.lower().endswith(".doc"):
        print("检测到 .doc 文件，正在转换为 .docx ...")
        new_path = convert_doc_to_docx(file_path)
        if new_path is None:
            print("❌ 转换失败，程序退出。")
            return
        file_path = new_path  # 用转换后的 docx 继续处理

    font_name = simpledialog.askstring(
        "输入字体",
        "请输入想要替换的字体（例如：Times New Roman）："
    )

    if not font_name:
        print("未输入字体，程序停止。")
        return

    font_size = simpledialog.askstring(
        "字号（可选）",
        "请输入字号（例如12；留空则不修改字号）："
    )

    if font_size:
        font_size = int(font_size)
    else:
        font_size = None

    process_docx(file_path, font_name, font_size)


if __name__ == "__main__":
    main()
