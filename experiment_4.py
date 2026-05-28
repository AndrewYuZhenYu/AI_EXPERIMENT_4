import json
import requests
from pptx import Presentation

# 配置大模型 API 参数
API_KEY = "sk-1sEzDz5rO6oSTgNP44DdA377F73e4872B3AeB295F0C80c9f"  # 你的 API_KEY
BASE_URL = "https://aihubmix.com/v1/chat/completions"


def generate_ppt_structure(prompt):
    """
    使用 requests 调用兼容 OpenAI 接口的 API，获取大模型生成的 PPT 结构化 JSON 数据
    """
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }

    payload = {
        "model": "gpt-5.5-free",
        "messages": [
            {
                "role": "system",
                "content": "你是一个PPT生成助手。请以严格的JSON格式输出，只输出JSON，不要有任何其他文本。"
            },
            {
                "role": "user",
                "content": prompt
            }
        ],
        "temperature": 0.3
    }

    try:
        response = requests.post(
            BASE_URL,
            headers=headers,
            json=payload,
            timeout=30
        )
        response.raise_for_status()
        result = response.json()
        generated_text = result["choices"][0]["message"]["content"]

        # 清理可能携带的 Markdown 代码块
        if generated_text.startswith("```"):
            lines = generated_text.split("\n")
            if lines[0].startswith("```"):
                # 【核心修复区】：彻底抛弃容易被截断的单行写法，改为绝对安全的多行判断
                if lines[-1] == "```":
                    generated_text = "\n".join(lines[1:-1])
                else:
                    generated_text = "\n".join(lines[1:])

        return generated_text

    except requests.exceptions.RequestException as e:
        print(f"请求错误: {e}")
        return None
    except (KeyError, IndexError) as e:
        print(f"解析响应时出错: {e}")
        return None


def create_ppt_from_json(data, filename="AI_PPT3.pptx"):
    """
    解析 JSON 数据并自动化生成 .pptx 文件
    """
    if not data:
        print("未获取到有效的 JSON 数据，取消生成 PPT。")
        return False

    try:
        ppt_data = json.loads(data)
        prs = Presentation()

        for slide in ppt_data["slides"]:
            # 使用索引为1的布局 (通常包含标题和内容占位符)
            slide_layout = prs.slide_layouts[1]
            slide_obj = prs.slides.add_slide(slide_layout)

            # 填充标题
            if slide_obj.shapes.title:
                slide_obj.shapes.title.text = slide.get("slide_title", "未命名幻灯片")

            # 填充内容列表 (bullet points)
            if len(slide_obj.placeholders) > 1:
                content = slide_obj.placeholders[1]
                content.text = ""
                for point in slide.get("bullet_points", []):
                    content.text += f"• {point}\n"

        prs.save(filename)
        print(f"PPT已成功保存为: {filename}")
        return True

    except json.JSONDecodeError as e:
        print(f"JSON解析错误: {e}")
        print("大模型返回的内容不是有效的 JSON 格式，返回内容如下：\n", data)
        return False
    except Exception as e:
        print(f"创建PPT时出错: {e}")
        return False


# 主程序执行入口
if __name__ == "__main__":
    # 1. 定义要求大模型生成的 Prompt
    prompt = """请根据以下主题生成一个10页的PPT结构。
主题：人工智能发展史
要求：
1. 输出JSON格式
2. 包含字段：slides
3. 每页包括：slide_title, bullet_points
"""

    print("正在请求大模型生成PPT结构，请稍候...")

    # 2. 调用大模型 API 并获取返回文本
    generated_text = generate_ppt_structure(prompt)

    if generated_text:
        print("大模型返回结果成功！")
        print("返回的 JSON 数据如下：\n", generated_text)

        # 3. 将返回的数据保存为 JSON 文件（暂时不生成 PPT）
        try:
            with open("ppt_structure.json", "w", encoding="utf-8") as f:
                f.write(generated_text)
            print("\n✅ 已成功将大模型返回的内容保存为 ppt_structure.json 文件。")
            print("（注：生成PPT的函数 create_ppt_from_json 仍保留在上方代码中，暂时被隐去调用）")
        except Exception as e:
            print(f"保存 JSON 文件时出错: {e}")

        # 如果后续实验需要生成 PPT，可以直接取消下面这行代码的注释：
        # create_ppt_from_json(generated_text)
    else:
        print("获取 PPT 结构失败，请检查网络或 API 密钥。")
        #fuck you bjtu