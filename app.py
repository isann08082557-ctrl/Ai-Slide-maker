import os
import re
import json
from flask import Flask, render_template, request, jsonify
from openai import OpenAI
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

app = Flask(__name__)

client = OpenAI(
    api_key=os.environ.get("GROQ_API_KEY"),
    base_url="https://api" + chr(46) + "groq" + chr(46) + "com/openai/v1"
)
MODEL_NAME = "openai/gpt-oss-20b"

sessions = {}

# ชุดสีระดับมืออาชีพ (พื้นหลัง, สีการ์ด, สีหัวข้อ, สีตัวอักษร, สีตกแต่ง)
STYLES = {
    "minimal": {
        "bg": RGBColor(245, 247, 250),
        "card": RGBColor(255, 255, 255),
        "title": RGBColor(17, 24, 39),
        "text": RGBColor(55, 65, 81),
        "accent": RGBColor(37, 99, 235)
    },
    "pastel": {
        "bg": RGBColor(255, 241, 242),
        "card": RGBColor(255, 255, 255),
        "title": RGBColor(159, 18, 57),
        "text": RGBColor(76, 29, 44),
        "accent": RGBColor(244, 63, 94)
    },
    "dark": {
        "bg": RGBColor(15, 23, 42),
        "card": RGBColor(30, 41, 59),
        "title": RGBColor(248, 250, 252),
        "text": RGBColor(203, 213, 225),
        "accent": RGBColor(56, 189, 248)
    }
}

def extract_json(text):
    match = re.search(r'\{.*\}', text, re.DOTALL)
    if match:
        return json.loads(match.group(0))
    return None

def chat_agent(session_id, user_msg):
    state = sessions.setdefault(session_id, {"history": [], "slides_json": None, "edit_count": 0})
    state["history"].append({"role": "user", "content": user_msg})
    
    system_prompt = """
    คุณคือแอดมิน AI รับทำสไลด์อัตโนมัติ คุยสุภาพ กระชับ
    1. ถามข้อมูลให้ครบ 2 อย่างคือ: หัวข้อสไลด์ (topic) และ จำนวนหน้า (pages แนะนำ 3-8 หน้า)
    2. เมื่อข้อมูลครบแล้ว ตอบกลับเป็น JSON เท่านั้น ห้ามมีข้อความอื่นปน:
       {"action": "generate", "topic": "หัวข้อ", "pages": 5}
    3. หากลูกค้าพิมพ์สั่งแก้ไขเนื้อหา ตอบกลับเป็น JSON เท่านั้น:
       {"action": "edit", "instruction": "สิ่งที่ให้แก้"}
    4. หากข้อมูลยังไม่ครบ ให้ถามลูกค้าตามปกติ
    """
    
    messages = [{"role": "system", "content": system_prompt}] + state["history"]
    res = client.chat.completions.create(model=MODEL_NAME, messages=messages)
    reply = res.choices[0].message.content.strip()
    state["history"].append({"role": "assistant", "content": reply})
    return reply

def generate_content(topic, pages, old_json=None, edit_note=None):
    if old_json and edit_note:
        prompt = f"เนื้อหาเดิม: {json.dumps(old_json, ensure_ascii=False)}\nแก้ไขตามนี้: {edit_note}\nตอบกลับเป็น JSON Object ที่มี key 'slides' เท่านั้น"
    else:
        prompt = f"""
        สร้างเนื้อหาสไลด์หัวข้อ "{topic}" จำนวน {pages} หน้า (หน้าแรกคือหน้าปก และหน้าถัดไปคือเนื้อหา)
        ตอบเป็น JSON Object ที่มี key 'slides' ข้างในเป็น list ดังนี้เท่านั้น ห้ามอธิบายเพิ่ม:
        {{
          "slides": [
            {{"title": "ชื่อเรื่องหลัก", "subtitle": "คำโปรยสั้นๆ สำหรับหน้าปก", "bullets": []}},
            {{"title": "หัวข้อหน้าที่ 2", "bullets": ["ประเด็นสำคัญข้อ 1", "ประเด็นสำคัญข้อ 2", "ประเด็นสำคัญข้อ 3"]}}
          ]
        }}
        """
    res = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"}
    )
    return json.loads(res.choices[0].message.content)

def create_pptx_file(session_id, slides_data, style_name):
    prs = Presentation()
    # ตั้งค่าหน้าจอแบบ Widescreen 16:9 (13.333 x 7.5 นิ้ว)
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    theme = STYLES[style_name]
    blank_layout = prs.slide_layouts[6] # ใช้หน้าว่างเพื่อจัดวางกราฟิกเองทั้งหมด
    slides_list = slides_data.get("slides", [])

    for idx, page in enumerate(slides_list):
        slide = prs.slides.add_slide(blank_layout)
        
        # 1. สีพื้นหลังหลัก
        bg = slide.background
        bg.fill.solid()
        bg.fill.fore_color.rgb = theme["bg"]

        if idx == 0:
            # ==========================================
            # ออกแบบหน้าปก (Title Slide) ให้ดูหรูหรา
            # ==========================================
            # แถบสีตกแต่งด้านซ้าย
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.6), Inches(7.5))
            bar.fill.solid()
            bar.fill.fore_color.rgb = theme["accent"]
            bar.line.fill.background()

            # กล่องหัวข้อหลักตรงกลาง
            title_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.2), Inches(10.3), Inches(2.0))
            tf_title = title_box.text_frame
            tf_title.word_wrap = True
            p_title = tf_title.paragraphs[0]
            p_title.text = page.get("title", "Presentation")
            p_title.font.size = Pt(46)
            p_title.font.bold = True
            p_title.font.color.rgb = theme["title"]

            # เส้นคั่น Accent Line
            line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.5), Inches(4.3), Inches(2.5), Inches(0.08))
            line.fill.solid()
            line.fill.fore_color.rgb = theme["accent"]
            line.line.fill.background()

            # คำโปรยหน้าปก (Subtitle)
            sub_box = slide.shapes.add_textbox(Inches(1.5), Inches(4.6), Inches(10.0), Inches(1.2))
            tf_sub = sub_box.text_frame
            tf_sub.word_wrap = True
            p_sub = tf_sub.paragraphs[0]
            p_sub.text = page.get("subtitle", "จัดทำโดยระบบ AI Slide Studio")
            p_sub.font.size = Pt(22)
            p_sub.font.color.rgb = theme["text"]

        else:
            # ==========================================
            # ออกแบบหน้าเนื้อหา (Content Slides) แบบมีกรอบการ์ด
            # ==========================================
            # แถบสีด้านบนสุด
            top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.15))
            top_bar.fill.solid()
            top_bar.fill.fore_color.rgb = theme["accent"]
            top_bar.line.fill.background()

            # หัวข้อของหน้านั้น
            header_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.5), Inches(1.0))
            tf_head = header_box.text_frame
            tf_head.word_wrap = True
            p_head = tf_head.paragraphs[0]
            p_head.text = page.get("title", "")
            p_head.font.size = Pt(32)
            p_head.font.bold = True
            p_head.font.color.rgb = theme["title"]

            # การ์ดสี่เหลี่ยมมุมมนรองรับเนื้อหา
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.7), Inches(11.733), Inches(4.9))
            card.fill.solid()
            card.fill.fore_color.rgb = theme["card"]
            card.line.color.rgb = theme["accent"]
            card.line.width = Pt(1)

            # ข้อความ Bullet Points ข้างในการ์ด
            body_box = slide.shapes.add_textbox(Inches(1.3), Inches(2.1), Inches(10.7), Inches(4.2))
            tf_body = body_box.text_frame
            tf_body.word_wrap = True
            for b_idx, b in enumerate(page.get("bullets", [])):
                p = tf_body.paragraphs[0] if b_idx == 0 else tf_body.add_paragraph()
                p.text = "▸  " + b
                p.font.size = Pt(22)
                p.font.color.rgb = theme["text"]
                p.space_after = Pt(16)

            # ตัวเลขบอกหน้ามุมขวาล่าง
            num_box = slide.shapes.add_textbox(Inches(11.5), Inches(6.8), Inches(1.2), Inches(0.4))
            p_num = num_box.text_frame.paragraphs[0]
            p_num.text = f"{idx + 1} / {len(slides_list)}"
            p_num.alignment = PP_ALIGN.RIGHT
            p_num.font.size = Pt(14)
            p_num.font.color.rgb = theme["text"]

    out_dir = f"static/{session_id}"
    os.makedirs(out_dir, exist_ok=True)
    file_path = f"{out_dir}/slide_{style_name}.pptx"
    prs.save(file_path)
    return f"/{file_path}"

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/chat", methods=["POST"])
def chat():
    try:
        data = request.json
        sid = data.get("session_id")
        msg = data.get("message")
        state = sessions.setdefault(sid, {"history": [], "slides_json": None, "edit_count": 0})

        reply = chat_agent(sid, msg)
        cmd = extract_json(reply)

        if cmd:
            if cmd.get("action") == "generate":
                slides_json = generate_content(cmd["topic"], cmd["pages"])
                state["slides_json"] = slides_json
                
                links = {}
                for st in ["minimal", "pastel", "dark"]:
                    links[st] = create_pptx_file(sid, slides_json, st)
                    
                return jsonify({
                    "reply": "สร้างสไลด์ดีไซน์ใหม่ทั้ง 3 สไตล์เสร็จแล้วครับ! กดโหลดดูหน้าปกและการ์ดเนื้อหาด้านล่างได้เลย (สั่งแก้ไขได้ฟรี 2 ครั้งครับ):",
                    "files": links
                })
                
            elif cmd.get("action") == "edit":
                if state["edit_count"] >= 2:
                    return jsonify({"reply": "ขออภัยครับ คุณใช้สิทธิ์แก้ไขฟรีครบ 2 ครั้งแล้วครับ"})
                state["edit_count"] += 1
                new_json = generate_content(None, None, state["slides_json"], cmd.get("instruction"))
                state["slides_json"] = new_json
                
                links = {}
                for st in ["minimal", "pastel", "dark"]:
                    links[st] = create_pptx_file(sid, new_json, st)
                    
                return jsonify({
                    "reply": f"แก้ไขเนื้อหาให้ใหม่ทั้ง 3 สไตล์แล้วครับ (ครั้งที่ {state['edit_count']}/2) กดโหลดไฟล์ใหม่ด้านล่างได้เลย:",
                    "files": links
                })

        return jsonify({"reply": reply})
    except Exception as e:
        print("ERROR:", e)
        return jsonify({"reply": f"เกิดข้อผิดพลาด: {str(e)}"})

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
