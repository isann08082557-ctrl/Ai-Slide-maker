import os
import re
import json
import urllib.parse
import requests
from io import BytesIO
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

def extract_json(text):
    match = re.search(r'\{.*\}', text, re.DOTALL)
    if match:
        return json.loads(match.group(0))
    return None

def hex_to_rgb(hex_color, fallback=(30, 30, 30)):
    try:
        hex_color = hex_color.lstrip('#')
        return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))
    except:
        return RGBColor(*fallback)

def chat_agent(session_id, user_msg):
    state = sessions.setdefault(session_id, {"history": [], "slides_data": None, "edit_count": 0})
    state["history"].append({"role": "user", "content": user_msg})
    
    system_prompt = """
    คุณคือแอดมิน AI รับทำสไลด์มืออาชีพ คุยสุภาพ กระชับ
    1. ถามข้อมูลลูกค้าให้ครบ 3 อย่าง:
       - หัวข้อสไลด์ (topic)
       - จำนวนหน้า (pages แนะนำ 3-8 หน้า)
       - แนว/สไตล์ที่ต้องการ (style เช่น สไตล์สวยหรู, สไตล์เป็นระเบียบมินิมอล, สไตล์เท่ๆ หรือกำหนดเอง)
    2. เมื่อได้ข้อมูลครบทั้ง 3 อย่างแล้ว ให้ตอบกลับเป็น JSON เท่านั้น ห้ามมีข้อความอื่นปน:
       {"action": "generate", "topic": "หัวข้อ", "pages": 5, "style": "สไตล์ที่ลูกค้าเลือก"}
    3. หากลูกค้าเห็นตัวอย่างแล้วไม่ถูกใจ สั่งแก้เนื้อหาหรือเปลี่ยนสี/สไตล์ ให้ตอบกลับเป็น JSON เท่านั้น:
       {"action": "edit", "instruction": "รายละเอียดที่ลูกค้าสั่งแก้ทั้งหมด"}
    4. หากข้อมูลยังไม่ครบ ให้พิมพ์ถามลูกค้าตามปกติ (ห้ามตอบเป็น JSON)
    """
    
    messages = [{"role": "system", "content": system_prompt}] + state["history"]
    res = client.chat.completions.create(model=MODEL_NAME, messages=messages)
    reply = res.choices[0].message.content.strip()
    state["history"].append({"role": "assistant", "content": reply})
    return reply

def generate_slide_plan(topic, pages, style, old_data=None, edit_note=None):
    if old_data and edit_note:
        prompt = f"""
        นี่คือข้อมูลสไลด์เดิม: {json.dumps(old_data, ensure_ascii=False)}
        ลูกค้าสั่งแก้ไขตามนี้: "{edit_note}"
        ปรับปรุงข้อมูล (ทั้งสี theme หรือเนื้อหา slides) ตามคำสั่งลูกค้า และตอบกลับเป็น JSON Object โครงสร้างเดิมเท่านั้น
        """
    else:
        prompt = f"""
        ออกแบบสไลด์หัวข้อ "{topic}" จำนวน {pages} หน้า ในสไตล์ "{style}"
        1. เลือกชุดสี Hex ให้เข้ากับสไตล์ "{style}" อย่างสวยงาม (bg=พื้นหลัง, card=สีกล่องข้อความ, title=สีหัวข้อ, text=สีเนื้อหา, accent=สีตกแต่ง)
        2. สร้างเนื้อหา {pages} หน้า โดยหน้าแรกเป็นหน้าปก และหน้าถัดไปเป็นเนื้อหา พร้อมคิด keyword ภาษาอังกฤษสั้นๆ (image_prompt) สำหรับสร้างภาพประกอบให้เข้ากับหน้านั้นๆ
        ตอบกลับเป็น JSON Object รูปแบบนี้เท่านั้น ห้ามอธิบายเพิ่ม:
        {{
          "theme": {{"bg": "#0f172a", "card": "#1e293b", "title": "#ffffff", "text": "#cbd5e1", "accent": "#38bdf8"}},
          "slides": [
            {{"title": "ชื่อเรื่องหลัก", "subtitle": "คำโปรยหน้าปก", "image_prompt": "futuristic technology background", "bullets": []}},
            {{"title": "หัวข้อหน้าที่ 2", "image_prompt": "modern clean illustration", "bullets": ["ประเด็นที่ 1", "ประเด็นที่ 2", "ประเด็นที่ 3"]}}
          ]
        }}
        """
    res = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"}
    )
    data = json.loads(res.choices[0].message.content)
    
    for s in data.get("slides", []):
        q = urllib.parse.quote(s.get("image_prompt", "abstract minimal art") + ", high quality, presentation illustration, no text")
        s["image_url"] = f"https://image" + chr(46) + f"pollinations" + chr(46) + f"ai/prompt/{q}?width=800&height=600&nologo=true"
    return data

def build_pptx_with_images(session_id, slide_data):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    t = slide_data.get("theme", {})
    c_bg = hex_to_rgb(t.get("bg", "#f8fafc"), (248, 250, 252))
    c_card = hex_to_rgb(t.get("card", "#ffffff"), (255, 255, 255))
    c_title = hex_to_rgb(t.get("title", "#0f172a"), (15, 23, 42))
    c_text = hex_to_rgb(t.get("text", "#334155"), (51, 65, 85))
    c_accent = hex_to_rgb(t.get("accent", "#2563eb"), (37, 99, 235))

    blank_layout = prs.slide_layouts[6]
    slides_list = slide_data.get("slides", [])

    for idx, page in enumerate(slides_list):
        slide = prs.slides.add_slide(blank_layout)
        bg = slide.background
        bg.fill.solid()
        bg.fill.fore_color.rgb = c_bg

        img_stream = None
        try:
            resp = requests.get(page.get("image_url"), timeout=8)
            if resp.status_code == 200:
                img_stream = BytesIO(resp.content)
        except:
            img_stream = None

        if idx == 0:
            if img_stream:
                slide.shapes.add_picture(img_stream, Inches(7.3), Inches(1.2), width=Inches(5.2), height=Inches(5.1))
            
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.4), Inches(7.5))
            bar.fill.solid()
            bar.fill.fore_color.rgb = c_accent
            bar.line.fill.background()

            title_box = slide.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(6.0), Inches(2.2))
            tf = title_box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = page.get("title", "")
            p.font.size = Pt(40)
            p.font.bold = True
            p.font.color.rgb = c_title

            line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.0), Inches(4.3), Inches(2.0), Inches(0.08))
            line.fill.solid()
            line.fill.fore_color.rgb = c_accent
            line.line.fill.background()

            sub_box = slide.shapes.add_textbox(Inches(1.0), Inches(4.6), Inches(6.0), Inches(1.2))
            tf_sub = sub_box.text_frame
            tf_sub.word_wrap = True
            p_sub = tf_sub.paragraphs[0]
            p_sub.text = page.get("subtitle", "")
            p_sub.font.size = Pt(20)
            p_sub.font.color.rgb = c_text

        else:
            top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.15))
            top_bar.fill.solid()
            top_bar.fill.fore_color.rgb = c_accent
            top_bar.line.fill.background()

            header_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.4), Inches(11.8), Inches(0.9))
            tf_head = header_box.text_frame
            tf_head.word_wrap = True
            p_head = tf_head.paragraphs[0]
            p_head.text = page.get("title", "")
            p_head.font.size = Pt(30)
            p_head.font.bold = True
            p_head.font.color.rgb = c_title

            card_w = Inches(7.2) if img_stream else Inches(11.9)
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(1.5), card_w, Inches(5.2))
            card.fill.solid()
            card.fill.fore_color.rgb = c_card
            card.line.color.rgb = c_accent
            card.line.width = Pt(1)

            body_box = slide.shapes.add_textbox(Inches(1.0), Inches(1.8), card_w - Inches(0.6), Inches(4.6))
            tf_body = body_box.text_frame
            tf_body.word_wrap = True
            for b_idx, b in enumerate(page.get("bullets", [])):
                p = tf_body.paragraphs[0] if b_idx == 0 else tf_body.add_paragraph()
                p.text = "▸ " + b
                p.font.size = Pt(20)
                p.font.color.rgb = c_text
                p.space_after = Pt(14)

            if img_stream:
                slide.shapes.add_picture(img_stream, Inches(8.2), Inches(1.5), width=Inches(4.4), height=Inches(5.2))

            num_box = slide.shapes.add_textbox(Inches(11.5), Inches(6.9), Inches(1.2), Inches(0.4))
            p_num = num_box.text_frame.paragraphs[0]
            p_num.text = f"{idx + 1} / {len(slides_list)}"
            p_num.alignment = PP_ALIGN.RIGHT
            p_num.font.size = Pt(14)
            p_num.font.color.rgb = c_text

    out_dir = f"static/{session_id}"
    os.makedirs(out_dir, exist_ok=True)
    file_path = f"{out_dir}/custom_presentation.pptx"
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
        state = sessions.setdefault(sid, {"history": [], "slides_data": None, "edit_count": 0})

        reply = chat_agent(sid, msg)
        cmd = extract_json(reply)

        if cmd:
            if cmd.get("action") == "generate":
                slide_data = generate_slide_plan(cmd["topic"], cmd["pages"], cmd["style"])
                state["slides_data"] = slide_data
                file_url = build_pptx_with_images(sid, slide_data)
                
                return jsonify({
                    "reply": "ออกแบบสไลด์พร้อมภาพประกอบเสร็จแล้วครับ! เลื่อนดูตัวอย่างทุกหน้าด้านล่างได้เลย หากไม่ถูกใจตรงไหนพิมพ์สั่งแก้สีหรือข้อความได้ทันทีครับ:",
                    "preview": slide_data,
                    "file_url": file_url
                })
                           elif cmd.get("action") == "edit":
                if state["edit_count"] >= 3:
                    return jsonify({"reply": "ขออภัยครับ คุณใช้สิทธิ์แก้ไขฟรีครบ 3 ครั้งแล้ว กดรับไฟล์ด้านล่างได้เลยครับ"})
                state["edit_count"] += 1
                new_data = generate_slide_plan(None, None, None, state["slides_data"], cmd.get("instruction"))
                state["slides_data"] = new_data
                file_url = build_pptx_with_images(sid, new_data)

                return jsonify({
                    "reply": f"ปรับแก้ดีไซน์และเนื้อหาให้ใหม่เรียบร้อยครับ (ครั้งที่ {state['edit_count']}/3) ลองดูตัวอย่างใหม่ด้านล่างได้เลย:",
                    "preview": new_data,
                    "file_url": file_url
                })

        return jsonify({"reply": reply})
    except Exception as e:
        print("ERROR:", e)
        return jsonify({"reply": f"เกิดข้อผิดพลาด: {str(e)}"})

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
 
