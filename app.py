from pptx import Presentation
from pptx.util import Inches, Pt
import pyttsx3
import requests
import json

# ---------------------- 填入你的 DeepSeek API Key ----------------------
DEEPSEEK_API_KEY = "sk-a0d8494071d34b35bc1e883ad9dcbb44"


# ---------------------- 调用 DeepSeek 生成【数据结构】知识 ----------------------
def generate_knowledge_by_deepseek(topic):
    url = "https://api.deepseek.com/chat/completions"

    prompt = f"""
    你是一位专业的计算机数据结构讲师。
    请详细讲解数据结构知识点：{topic}。
    严格按照JSON格式输出，不要加任何多余文字。
    必须包含以下8个字段：
    概念定义、核心特点、存储结构、基本操作、适用场景、时间复杂度、经典例题、易错点。
    例题要带答案解析。
    """

    payload = {
        "model": "deepseek-chat",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.2
    }

    headers = {
        "Authorization": f"Bearer {DEEPSEEK_API_KEY}",
        "Content-Type": "application/json"
    }

    try:
        response = requests.post(url, json=payload, headers=headers)
        response.raise_for_status()
        result_json = response.json()
        result = result_json["choices"][0]["message"]["content"]
        return json.loads(result)

    except Exception as e:
        print(f"❌ AI生成失败：{e}")
        return {
            "概念定义": f"{topic} 的定义",
            "核心特点": "无",
            "存储结构": "无",
            "基本操作": "无",
            "适用场景": "无",
            "时间复杂度": "无",
            "经典例题": "无",
            "易错点": "无"
        }


# ---------------------- 生成【数据结构专用PPT】----------------------
def generate_ppt(knowledge, topic):
    prs = Presentation("templates/math_template.pptx")

    slide1 = prs.slides[0]
    slide1.shapes.title.text = f"数据结构：{topic}"
    slide1.placeholders[1].text = "计算机专业课件"

    slide2 = prs.slides.add_slide(prs.slide_layouts[1])
    slide2.shapes.title.text = "概念定义"
    slide2.placeholders[1].text = knowledge["概念定义"]

    slide3 = prs.slides.add_slide(prs.slide_layouts[1])
    slide3.shapes.title.text = "核心特点"
    slide3.placeholders[1].text = knowledge["核心特点"]

    slide4 = prs.slides.add_slide(prs.slide_layouts[1])
    slide4.shapes.title.text = "存储结构"
    slide4.placeholders[1].text = knowledge["存储结构"]

    slide5 = prs.slides.add_slide(prs.slide_layouts[1])
    slide5.shapes.title.text = "基本操作"
    slide5.placeholders[1].text = knowledge["基本操作"]

    slide6 = prs.slides.add_slide(prs.slide_layouts[1])
    slide6.shapes.title.text = "时间复杂度 + 适用场景"
    slide6.placeholders[1].text = f"时间复杂度：{knowledge['时间复杂度']}\n\n适用场景：{knowledge['适用场景']}"

    slide7 = prs.slides.add_slide(prs.slide_layouts[1])
    slide7.shapes.title.text = "经典例题（含解析）"
    slide7.placeholders[1].text = knowledge["经典例题"]

    slide8 = prs.slides.add_slide(prs.slide_layouts[1])
    slide8.shapes.title.text = "易错点"
    slide8.placeholders[1].text = knowledge["易错点"]

    ppt_path = f"数据结构_{topic}_课件.pptx"
    prs.save(ppt_path)
    print(f"✅ PPT生成完成：{ppt_path}")


# ---------------------- 生成语音讲解 ----------------------
def generate_audio(knowledge, topic):
    engine = pyttsx3.init()
    engine.setProperty("rate", 150)
    text = f"""
    今天学习数据结构：{topic}。
    概念：{knowledge['概念定义']}
    特点：{knowledge['核心特点']}
    时间复杂度：{knowledge['时间复杂度']}
    易错点：{knowledge['易错点']}
    """
    engine.save_to_file(text, f"数据结构_{topic}_讲解.mp3")
    engine.runAndWait()
    print("✅ 语音讲解生成完成！")


# ---------------------- 主程序 ----------------------
def main():
    print("===== 🖥️ 数据结构 AI 课件生成器 =====")
    topic = input("请输入数据结构知识点：")
    print("\n📝 AI正在生成专业数据结构知识...")
    knowledge = generate_knowledge_by_deepseek(topic)
    generate_ppt(knowledge, topic)
    generate_audio(knowledge, topic)
    print("\n🎉 数据结构课件生成完成！")


if __name__ == "__main__":
    main()