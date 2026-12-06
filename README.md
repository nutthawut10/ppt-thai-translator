<div align="center">
  <h1>PPT Thai Translator</h1>
  <p>
    Translate Thai PowerPoint (<code>.pptx</code>) decks into English without breaking your layout — including text inside embedded images.
    <br />
    เครื่องมือแปลสไลด์ PowerPoint (<code>.pptx</code>) ภาษาไทยเป็นภาษาอังกฤษแบบคงการจัดวางเดิม รองรับทั้งข้อความ ตาราง และข้อความในรูปภาพด้วย OCR
  </p>

  <p>
    <img src="https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat-square&logo=python&logoColor=white" alt="Python 3.9+" />
    <img src="https://img.shields.io/badge/python--pptx-Layout%20Preserved-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white" alt="python-pptx" />
    <img src="https://img.shields.io/badge/EasyOCR-Image%20Text-009688?style=flat-square" alt="EasyOCR" />
    <img src="https://img.shields.io/badge/Google%20Translate%20%2B%20Groq-Fallback-4285F4?style=flat-square" alt="Translation Engine" />
    <img src="https://img.shields.io/badge/License-MIT-22C55E?style=flat-square" alt="MIT License" />
  </p>

  <p>
    <a href="#english">English</a> •
    <a href="#ภาษาไทย">ภาษาไทย</a> •
    <a href="#how-it-works">How It Works</a> •
    <a href="#usage">Usage</a>
  </p>
</div>

---

![Before and After PowerPoint Translation](docs/images/before-after.jpg)

---

<a name="english"></a>
## English

Translating large corporate PowerPoint decks from Thai to English by hand is tedious — and most online converters either mess up fonts and tables or completely ignore text baked inside screenshots, charts, and diagrams.

**PPT Thai Translator** is a lightweight Python CLI script built to solve that exact problem. It translates text boxes, tables, and grouped shapes **in-place** so your slide styling stays intact, and uses **EasyOCR** to detect Thai text inside images, cleanly mask out the original text using sampled background colors, and place **editable English textboxes** right where the original labels were.

### Features

- **In-place text & table translation** — Replaces paragraph text directly inside existing shapes, table cells, and nested grouped shapes while preserving font styling and alignment.
- **Image OCR with editable overlays** — Detects Thai text inside embedded PNG/JPEG images via `EasyOCR`, erases the original text by sampling surrounding edge pixels, and overlays transparent, editable PowerPoint textboxes at matching coordinates.
- **Free primary engine + LLM fallback** — Uses Google Translate (`deep-translator`) by default with no API key required, and automatically falls back to **Groq (`llama-3.3-70b-versatile`)** if `GROQ_API_KEY` is configured.
- **Slide range selection** — Translate the entire deck (`--all`) or target specific slides (`--start` / `--end`) while keeping the rest of the presentation untouched.
- **100% editable output** — Produces a standard `.pptx` file that opens cleanly in Microsoft PowerPoint, Google Slides, or Keynote so you can tweak any wording afterward.

<a name="how-it-works"></a>
### How It Works

![Architecture Diagram](docs/images/architecture.jpg)

1. **Parse slides** — Opens the input `.pptx` using `python-pptx` and walks through every shape, table cell, group, and picture on the selected slides.
2. **Translate native text** — Joins runs per paragraph, translates Thai text to English, and writes the result back into the original run so formatting is preserved.
3. **Process embedded images** — Runs `EasyOCR` (`['th', 'en']`), samples edge pixels around each bounding box to estimate the background color, paints over the Thai text, updates the embedded image blob, and maps pixel coordinates to slide EMU coordinates to insert editable textboxes.
4. **Save output** — Writes the translated presentation to the specified output path without modifying the original file.

### Installation

```bash
git clone https://github.com/nutthawut10/ppt-thai-translator.git
cd ppt-thai-translator

# Optional: create a virtual environment
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

pip install -r requirements.txt
```

> **Note:** On the first run, EasyOCR will automatically download the Thai and English OCR model weights (a one-time download).

#### Optional: Enable Groq Fallback

Google Translate works out of the box without any keys. If you want an LLM fallback when Google Translate hits a transient error, copy `.env.example` to `.env` and add your key:

```bash
cp .env.example .env
```

```env
GROQ_API_KEY=your_groq_api_key_here
```

<a name="usage"></a>
### Usage

**Translate all slides:**
```bash
python translate_ppt.py -i presentation.pptx -o presentation_EN.pptx --all
```

**Translate a specific slide range (e.g., slides 5 to 12):**
```bash
python translate_ppt.py -i presentation.pptx -o presentation_EN.pptx -s 5 -e 12
```

**Interactive mode** (prompts you to pick all slides or a slide range):
```bash
python translate_ppt.py -i presentation.pptx -o presentation_EN.pptx
```

| Flag | Description | Default |
| :--- | :--- | :--- |
| `-i`, `--input` | Path to the source Thai `.pptx` file | `input.pptx` |
| `-o`, `--output` | Path to save the translated `.pptx` file | `output_EN.pptx` |
| `-s`, `--start` | First slide to translate (1-based index) | `1` |
| `-e`, `--end` | Last slide to translate (1-based index) | Last slide |
| `--all` | Translate all slides without interactive prompt | `False` |

### Tips & Known Limitations

- **Mixed formatting inside a single paragraph**: Because runs within a paragraph are merged before translating to keep sentence grammar natural, the translated paragraph inherits the formatting of the first run.
- **CPU speed for OCR**: EasyOCR runs on CPU by default (`gpu=False`) for broad compatibility. Decks with many high-resolution images will take longer; if you have a CUDA GPU, you can switch `gpu=True` in `translate_ppt.py`.
- **Complex image backgrounds**: Solid or simple gradient backgrounds erase cleanly; busy photographic backgrounds may need minor manual touch-ups in PowerPoint.

---

<a name="ภาษาไทย"></a>
## ภาษาไทย

เวลาต้องแปลไฟล์ PowerPoint ภาษาไทยจำนวนหลายสิบสไลด์เป็นภาษาอังกฤษ ปัญหาที่เจอบ่อยคือการมานั่ง copy-paste ทีละกล่องเสียเวลามาก ส่วนเว็บแปลออนไลน์มักจะทำฟอนต์เพี้ยน ตารางเละ และแปลข้อความที่ฝังอยู่ในรูปภาพ (เช่น กราฟ แผนภาพ หรือ screenshot) ไม่ได้

**PPT Thai Translator** เป็นสคริปต์ Python แบบ CLI ที่ทำขึ้นมาเพื่อแก้ปัญหานี้โดยเฉพาะ โดยจะแปลข้อความในกล่องข้อความ ตาราง และกลุ่มวัตถุ (Group Shapes) **แบบแทนที่ในตำแหน่งเดิม** เพื่อคงรูปแบบการจัดวางให้มากที่สุด และใช้ **EasyOCR** ช่วยอ่านข้อความภาษาไทยในรูปภาพ ลบข้อความเดิมด้วยสีพื้นหลังรอบข้าง แล้ววาง **กล่องข้อความภาษาอังกฤษแบบแก้ไขได้ (Editable Textbox)** ทับในตำแหน่งเดิมให้เลย

### จุดเด่นของเครื่องมือ

- **แปลข้อความและตารางโดยคงโครงสร้างเดิม** — แทนที่ข้อความในกล่องข้อความ เซลล์ตาราง และ Group Shapes ที่ซ้อนกันอยู่โดยตรง ลดปัญหาเลย์เอาต์เลื่อน
- **อ่านและแปลข้อความในรูปภาพด้วย EasyOCR** — ตรวจจับข้อความไทยในภาพ PNG/JPEG สุ่มสีพื้นหลังรอบกรอบข้อความเพื่อลบคำเดิมออก แล้วสร้าง Textbox ภาษาอังกฤษแบบโปร่งใสวางทับในพิกัดเดิม ทำให้เปิดไปแก้คำต่อใน PowerPoint ได้ทันที
- **ใช้งานฟรีด้วย Google Translate พร้อมระบบสำรอง Groq AI** — ค่าเริ่มต้นใช้ `deep-translator` (Google Translate) ฟรี ไม่ต้องใส่ API Key และสามารถใส่ `GROQ_API_KEY` เพิ่มเพื่อให้สลับไปใช้โมเดล `llama-3.3-70b-versatile` อัตโนมัติกรณีแปลไม่ผ่าน
- **เลือกแปลเฉพาะบางหน้าได้** — จะแปลทั้งไฟล์ (`--all`) หรือระบุช่วงหน้า (`-s` / `-e`) เพื่อเทสต์ก่อนก็ได้ โดยไฟล์ผลลัพธ์จะยังคงสไลด์ทั้งหมดไว้ครบ
- **ไฟล์ผลลัพธ์แก้ไขได้ 100%** — บันทึกเป็นไฟล์ `.pptx` มาตรฐาน เปิดแก้ไขต่อใน Microsoft PowerPoint หรือ Google Slides ได้ปกติ

### วิธีติดตั้ง

```bash
git clone https://github.com/nutthawut10/ppt-thai-translator.git
cd ppt-thai-translator

# สร้าง Virtual Environment (แนะนำ)
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

pip install -r requirements.txt
```

> **หมายเหตุ:** การรันครั้งแรก EasyOCR จะดาวน์โหลดไฟล์โมเดลภาษาไทยและอังกฤษอัตโนมัติ (โหลดแค่ครั้งแรกครั้งเดียว)

#### การตั้งค่า Groq API Key (ไม่บังคับ)

ถ้าต้องการให้มีระบบสำรองเวลา Google Translate มีปัญหา ให้คัดลอกไฟล์ `.env.example` เป็น `.env` แล้วใส่คีย์ของคุณลงไป:

```env
GROQ_API_KEY=your_groq_api_key_here
```

### วิธีใช้งาน

**แปลทุกสไลด์ในไฟล์:**
```bash
python translate_ppt.py -i presentation.pptx -o presentation_EN.pptx --all
```

**แปลเฉพาะช่วงสไลด์ (เช่น หน้า 5 ถึงหน้า 12):**
```bash
python translate_ppt.py -i presentation.pptx -o presentation_EN.pptx -s 5 -e 12
```

**โหมดโต้ตอบ (Interactive)** — โปรแกรมจะถามให้เลือกว่าจะแปลทั้งหมดหรือระบุเลขหน้า:
```bash
python translate_ppt.py -i presentation.pptx -o presentation_EN.pptx
```

### ข้อแนะนำและข้อจำกัดที่ควรรู้

- **รูปแบบตัวอักษรในย่อหน้าเดียวกัน**: สคริปต์จะรวมคำในย่อหน้าเดียวกันก่อนแปลเพื่อให้ประโยคภาษาอังกฤษเป็นธรรมชาติ ดังนั้นรูปแบบตัวอักษรจะอ้างอิงตามส่วนแรกของย่อหน้านั้น
- **ความเร็วในการทำ OCR**: ค่าเริ่มต้นตั้งให้ EasyOCR รันบน CPU (`gpu=False`) เพื่อให้ใช้งานได้กับทุกเครื่อง หากสไลด์มีรูปภาพความละเอียดสูงจำนวนมากจะใช้เวลาสักครู่ (ถ้าเครื่องมีการ์ดจอ CUDA สามารถปรับ `gpu=True` ใน `translate_ppt.py` ได้)
- **รูปภาพที่มีพื้นหลังซับซ้อน**: ภาพพื้นหลังสีเรียบหรือไดอะแกรมจะลบข้อความเดิมได้เนียน ส่วนภาพถ่ายที่มีพื้นหลังรายละเอียดเยอะอาจต้องเข้าไปเก็บงานเล็กน้อยใน PowerPoint

---

## Project Structure

```text
ppt-thai-translator/
├── translate_ppt.py       # Main CLI script (PPTX parser, translator & EasyOCR image overlay)
├── requirements.txt       # Python dependencies
├── .env.example           # Optional Groq API key template
├── .gitignore             # Excludes .pptx files, .env, and Python cache
├── docs/
│   └── images/
│       ├── before-after.jpg   # Visual before/after translation example
│       └── architecture.jpg   # Processing pipeline diagram
├── LICENSE                # MIT License
└── README.md              # Documentation (EN / TH)
```

## License

This project is licensed under the [MIT License](LICENSE).
