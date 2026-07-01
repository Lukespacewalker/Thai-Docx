---
name: create_thai_docx
description: Skill for creating Microsoft Word (Docx) files containing Thai text. Ensures Complex Script (CS) language and fonts are correctly set in the XML to prevent spell check errors and word wrapping issues.
author: Lukespacewalker
---

# Create Thai Docx

When working with `python-docx` to generate or modify Word documents containing Thai text, you must explicitly set the Complex Script (CS) properties in the underlying XML. If you only set the standard font and language, Microsoft Word may treat the Thai text as English, resulting in red spell-check squiggly lines and incorrect word segmentation/wrapping.

## Guidelines for Thai Text in `python-docx`

1. **Font Properties (`w:rFonts`)**:
   Always set the `w:cs` (Complex Script) attribute to your desired Thai font (e.g., "TH Sarabun New").
   
2. **Language Properties (`w:lang`)**:
   Create a `<w:lang>` element in the run properties (`rPr`) and set `w:val="th-TH"` and `w:bidi="th-TH"`. This tells Word that the language is Thai for both standard and complex scripts.

3. **Mixed Language Text (Thai + English)**:
   If a paragraph contains both English and Thai text, you **MUST** split them into separate runs. If you mix them in a single run set to `th-TH`, Word will attempt to spell-check the English words using the Thai dictionary. Use the `add_mixed_text` helper function (or equivalent regex splitting logic) to automatically separate them.

## Implementation

When a user asks you to generate a Thai Word document (`.docx`), **do not write the complex script tags manually from scratch**. Instead, utilize the helper script provided in this skill:

**Python Script Path**: `scripts/thai_docx_helper.py` (Relative to this SKILL.md file)
**TypeScript Path**: `scripts/thai_docx_helper.ts` (Relative to this SKILL.md file) for Bun and Deno runtimes

1. **Read the correct script**: Depending on the user's technology stack (Python vs Node.js/Bun), read the contents of the corresponding helper script.
2. **Use the functions**: Copy the functions (e.g. `set_thai_run`, `add_mixed_text`, or `getMixedTextRuns`) into the project's source code, or import them directly.
3. **Always use `add_mixed_text`**: For any paragraph that might contain both English and Thai, use `add_mixed_text` instead of standard `add_run()` to ensure spell-checking works flawlessly for both languages.

## How to use this skill
Whenever a user asks to generate a Thai Word document, use the provided helper script to ensure the Thai text is formatted flawlessly. Always remember to use fonts commonly available for Thai, such as "TH Sarabun New", "TH SarabunPSK", "Angsana New", or "Cordia New".

---
*Skill created and refined by the USER (Lukespacewalker / Sutti).*
