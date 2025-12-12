from docx import Document
import json

# 读取docx文件
doc = Document('汉斯·罗斯林《事实》13个问题及答案.docx')

# 提取所有段落内容
all_text = []
for para in doc.paragraphs:
    text = para.text.strip()
    if text:
        # 替换多个空格为单个空格
        import re
        text = re.sub(r'\s+', ' ', text)
        all_text.append(text)

# 手动创建问题和答案数据结构
questions = [
    {
        "id": 1,
        "question": "在全世界所有的低收入国家里面，有多少百分比的女孩能够上完小学？",
        "options": [
            {"letter": "A", "text": "20%"},
            {"letter": "B", "text": "40%"},
            {"letter": "C", "text": "60%"}
        ],
        "correct_answer": {"letter": "C", "text": "60%"}
    },
    {
        "id": 2,
        "question": "全世界最多的人口生活在什么样的国家？",
        "options": [
            {"letter": "A", "text": "低收入国家"},
            {"letter": "B", "text": "中等收入国家"},
            {"letter": "C", "text": "高收入国家"}
        ],
        "correct_answer": {"letter": "B", "text": "中等收入国家"}
    },
    {
        "id": 3,
        "question": "在过去的20年里，全世界生活在极度贫困状态下的人口是如何变化的？",
        "options": [
            {"letter": "A", "text": "几乎翻倍"},
            {"letter": "B", "text": "保持不变"},
            {"letter": "C", "text": "几乎减半"}
        ],
        "correct_answer": {"letter": "C", "text": "几乎减半"}
    },
    {
        "id": 4,
        "question": "全世界人口的预期寿命现在是多少岁？",
        "options": [
            {"letter": "A", "text": "50岁"},
            {"letter": "B", "text": "60岁"},
            {"letter": "C", "text": "70岁"}
        ],
        "correct_answer": {"letter": "C", "text": "70岁"}
    },
    {
        "id": 5,
        "question": "今天全世界有20亿儿童，他们的年龄从0到15岁，那么根据联合国的预测，到2100年，全世界会有多少儿童？",
        "options": [
            {"letter": "A", "text": "10亿"},
            {"letter": "B", "text": "30亿"},
            {"letter": "C", "text": "20亿"}
        ],
        "correct_answer": {"letter": "C", "text": "20亿"}
    },
    {
        "id": 6,
        "question": "联合国预测，到2100年，世界人口将增加40亿，那么请问主要原因是什么？",
        "options": [
            {"letter": "A", "text": "将会有更多的儿童（0到15岁）"},
            {"letter": "B", "text": "将会有更多的成年人（15到74岁）"},
            {"letter": "C", "text": "将会有更多的老年人（75岁及以上）"}
        ],
        "correct_answer": {"letter": "B", "text": "将会有更多的成年人（15到74岁）"}
    },
    {
        "id": 7,
        "question": "在过去的100年间，死于自然灾害的人数是如何变化的？",
        "options": [
            {"letter": "A", "text": "几乎翻倍"},
            {"letter": "B", "text": "保持不变"},
            {"letter": "C", "text": "几乎减半"}
        ],
        "correct_answer": {"letter": "C", "text": "几乎减半"}
    },
    {
        "id": 8,
        "question": "当今世界上的人口数量接近70亿，下面10亿以上的国家分别占有几个？",
        "options": [
            {"letter": "A", "text": "亚洲4个，非洲2个，美洲1个，欧洲及其他0个"},
            {"letter": "B", "text": "亚洲3个，非洲1个，美洲2个，欧洲及其他1个"},
            {"letter": "C", "text": "亚洲2个，非洲2个，美洲2个，欧洲及其他1个"}
        ],
        "correct_answer": {"letter": "A", "text": "亚洲4个，非洲2个，美洲1个，欧洲及其他0个"}
    },
    {
        "id": 9,
        "question": "现在全世界有多少一岁儿童接种过疫苗？",
        "options": [
            {"letter": "A", "text": "20%"},
            {"letter": "B", "text": "50%"},
            {"letter": "C", "text": "80%"}
        ],
        "correct_answer": {"letter": "C", "text": "80%"}
    },
    {
        "id": 10,
        "question": "在全世界范围内，30岁的男人平均接受教育的时间超过10年。请问30岁的女性，平均在学校接受教育的时间是多少年？",
        "options": [
            {"letter": "A", "text": "9年"},
            {"letter": "B", "text": "5年"},
            {"letter": "C", "text": "7年"}
        ],
        "correct_answer": {"letter": "A", "text": "9年"}
    },
    {
        "id": 11,
        "question": "在1996年，老虎、大熊猫和黑犀牛被列为濒危动物，那么请问到今天这三种动物中的哪些还是濒危动物？",
        "options": [
            {"letter": "A", "text": "老虎和大熊猫"},
            {"letter": "B", "text": "黑犀牛和老虎"},
            {"letter": "C", "text": "全部都不是"}
        ],
        "correct_answer": {"letter": "C", "text": "全部都不是"}
    },
    {
        "id": 12,
        "question": "全世界有多少人能够使用电？",
        "options": [
            {"letter": "A", "text": "40%"},
            {"letter": "B", "text": "60%"},
            {"letter": "C", "text": "80%"}
        ],
        "correct_answer": {"letter": "C", "text": "80%"}
    },
    {
        "id": 13,
        "question": "全球气候专家预测，在接下来的100年中，全球的平均温度将？",
        "options": [
            {"letter": "A", "text": "升高"},
            {"letter": "B", "text": "保持不变"},
            {"letter": "C", "text": "降低"}
        ],
        "correct_answer": {"letter": "A", "text": "升高"}
    }
]

# 生成JSON数据
json_data = json.dumps(questions, ensure_ascii=False, indent=2)
print(json_data)

# 保存到文件
with open('questions.json', 'w', encoding='utf-8') as f:
    f.write(json_data)
