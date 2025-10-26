  # tao_file_word.py
# Tạo file Word .docx thuyết minh về sóng thần (Python 3)
# Cần cài: pip install python-docx

from docx import Document

def tao_file_word():
    # Tạo tài liệu Word mới
    doc = Document()

    # Thêm tiêu đề
    doc.add_heading("TestTest", level=1)

    # Nội dung bài văn (613 chữ)
    text = """
test
"""

    # Thêm đoạn văn vào tài liệu
    doc.add_paragraph(text)

    # Lưu file
    ten_file = "Test.docx"
    doc.save(ten_file)
    print(f"✅ Đã tạo file Word: {ten_file}")

if __name__ == "__main__":
    tao_file_word()
