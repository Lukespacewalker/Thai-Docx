# 🇹🇭 Thai Docx Helper for Python & Node.js

A lightweight helper utility for `python-docx` to correctly format Thai text by explicitly setting the **Complex Script (CS)** and Language properties in the underlying XML. 

## 🌟 Why do we need this? / ทำไมถึงต้องใช้สคริปต์นี้?

**[EN]** When generating Word documents with `python-docx`, Microsoft Word might treat Thai text as English by default. This causes:
- ❌ Annoying red spell-check squiggly lines under every Thai word.
- ✂️ Incorrect word wrapping and line breaks.

This script solves the issue by correctly injecting `<w:lang w:val="th-TH" w:bidi="th-TH"/>` and complex script font tags (`w:cs`) into your paragraphs and runs!

**[TH]** เวลาสร้างไฟล์ Word ด้วย `python-docx` ปกติแล้วโปรแกรม Microsoft Word จะมองตัวอักษรภาษาไทยเป็นภาษาอังกฤษ (en-US) ซึ่งทำให้เกิดปัญหา:
- ❌ มีเส้นใต้สีแดง (Spell-check) แจ้งเตือนคำผิดใต้ภาษาไทยเต็มไปหมด
- ✂️ การตัดคำผิดพลาด บรรทัดขาดๆ เกินๆ ทับกัน

สคริปต์นี้จะเข้าไปแก้ปัญหาโดยการฝังแท็กภาษาแบบ Complex Script (`th-TH`) ลงไปในระดับ XML (Run Properties) ทำให้ Word เข้าใจว่านี่คือภาษาไทย และตรวจตัวสะกดรวมถึงตัดคำได้อย่างสมบูรณ์แบบ! 🎉

## 🚀 Features / ฟีเจอร์หลัก

- 🎯 **`set_thai_run(run, font_name)`**: Enforce Thai language properties on a specific `python-docx` Run. (ตั้งค่า Run นั้นๆ ให้รับรู้ว่าเป็นภาษาไทยเต็มรูปแบบ)
- 🔀 **`add_mixed_text(paragraph, text, font_name)`**: Automatically splits a string of mixed English and Thai text into separate runs so that Microsoft Word can spell-check **both** languages simultaneously! (ตัวช่วยแยกข้อความภาษาไทยและอังกฤษออกจากกันอัตโนมัติ เพื่อให้ตรวจตัวสะกดได้ทั้ง 2 ภาษาในบรรทัดเดียวกันอย่างถูกต้อง)

## 🛠️ Usage / วิธีใช้งาน

1. See `.agents/skills/thai_docx/scripts/thai_docx_helper.py` for Python or `thai_docx_helper.ts` for Node.js / Bun. (ดูโค้ดหลักของฟังก์ชันนี้ได้ในโฟลเดอร์ของ Skill มีทั้ง Python และ TS)
2. Run `example.py` to see it in action, or use the snippet below: (รัน `example.py` เพื่อดูตัวอย่างการทำงานของฝั่ง Python หรือดูตัวอย่างโค้ดด้านล่าง)

```python
from docx import Document
# Assuming you have the helper functions in your project
from thai_docx_helper import set_thai_run, add_mixed_text

doc = Document()

# Example 1: Add a mixed language paragraph 🇹🇭 + 🇬🇧
p = doc.add_paragraph()
add_mixed_text(p, "นี่คือข้อความภาษาไทย mixed with English text เพื่อทดสอบ Spell Check ทั้งสองภาษา", font_name="TH Sarabun New")

# Example 2: Manually formatting a specific run 📝
p2 = doc.add_paragraph()
run = p2.add_run("ข้อความภาษาไทยล้วนๆ")
set_thai_run(run, font_name="TH Sarabun New")

doc.save("output.docx")
```

## 👨‍💻 Author / ผู้สร้าง
Created with ❤️ by **Lukespacewalker (Sutti)** ✨
