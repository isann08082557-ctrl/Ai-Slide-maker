import os
import re
import json
from flask import Flask, render_template, request, jsonify
from openai import OpenAI
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor

app = Flask(__name__)

# ใส่ API Key ของ Groq (ขึ้นต้นด้วย gsk_...) แทนที่คำว่า YOUR_GROQ_KEY
client = OpenAI(
    api_key=os.environ.get("GROQ_API_KEY"),
    base_url="https://api" + chr(46) + "groq" + chr(46) + "com/openai/v1"
)

    
    
MODEL_NAME = "openai/gpt-oss-20b"



sessions = {}

STYLES = {
    "minimal": {"bg": RGBColor(250, 250, 250), "title": RGBColor(30, 30, 30), "text": RGBColor(80, 80, 80)},
    "pastel":  {"bg": RGBColor(255, 240, 245), "title": RGBColor(180, 60, 100), "text": RGBColor(90, 70, 80)},
    "dark":    {"bg": RGBColor(25, 28, 36),    "title": RGBColor(100, 200, 255), "text": RGBColor(220, 220, 230)}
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
       {"action": "generate", "topic": "หัวข้อ", "pages": 4}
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
        สร้างเนื้อหาสไลด์หัวข้อ "{topic}" จำนวน {pages} หน้า
        ตอบเป็น JSON Object ที่มี key 'slides' ข้างในเป็น list ดังนี้เท่านั้น ห้ามอธิบายเพิ่ม:
        {{"slides": [{{"title": "หัวข้อหน้า 1", "bullets": ["ข้อ 1", "ข้อ 2", "ข้อ 3"]}}]}}
        """
    res = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"}
    )
    return json.loads(res.choices[0].message.content)

def create_pptx_file(session_id, slides_data, style_name):
    prs = Presentation()
    theme = STYLES[style_name]
    layout = prs.slide_layouts[1]

    for page in slides_data.get("slides", []):
        slide = prs.slides.add_slide(layout)
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = theme["bg"]

        title_shape = slide.shapes.title
        title_shape.text = page.get("title", "")
        title_shape.text_frame.paragraphs[0].font.color.rgb = theme["title"]
        title_shape.text_frame.paragraphs[0].font.bold = True

        body_shape = slide.shapes.placeholders[1]
        tf = body_shape.text_frame
        tf.clear()
        for idx, b in enumerate(page.get("bullets", [])):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.text = "• " + b
            p.font.color.rgb = theme["text"]
            p.font.size = Pt(20)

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
                    "reply": "สร้างสไลด์เสร็จทั้ง 3 สไตล์แล้วครับ! กดปุ่มด้านล่างเพื่อโหลดดูแต่ละแบบได้เลย หากอยากแก้ข้อความตรงไหนพิมพ์บอกผมได้ครับ (แก้ฟรี 2 ครั้ง)",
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
    app.run(host="127.0.0.1", port=5000)
