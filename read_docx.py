from docx import Document

# 读取docx文件
doc = Document('汉斯·罗斯林《事实》13个问题及答案.docx')

# 提取所有段落内容
all_text = []
for para in doc.paragraphs:
    if para.text.strip():
        all_text.append(para.text.strip())

# 打印提取的内容，以便了解结构
for i, text in enumerate(all_text):
    print(f"{i+1}. {text}")
