# Abdel-Daim SPLE Quiz Skill

> Explain all four, recall none.

Created by Mohamed Abdel-Daim.

DOI: [10.5281/zenodo.25535333](https://doi.org/10.5281/zenodo.25535333) (version 1.1, archived on Zenodo).

## How to cite
Abdel-Daim, M. M. (2026). Abdel-Daim SPLE Quiz Skill (Version 1.1) [Computer software]. Zenodo. https://doi.org/10.5281/zenodo.25535333

Turn a question sheet into editable PowerPoint quiz decks: 30 SPLE-style questions in two parts,
a 5-second timer, explanations for every option, running score and references.

## Quick start
    pip install python-pptx openpyxl
    python3 scripts/make_pptx.py examples/sample-questions.xlsx "Pharmacology" --sample --out decks

As an AI agent skill: copy this folder into your agent's skills folder. See `SKILL.md`.

![Sample slide](docs/preview.png)

## بالعربي
أداة تحول ملف أسئلة (Excel) إلى عرض PowerPoint لأسئلة مراجعة على نمط SPLE: ثلاثون سؤالًا في جزأين،
ومؤقت 5 ثوانٍ، وشرح لكل اختيار، ثم تسجيل الصوت وتصدير الفيديو من PowerPoint.
الأسئلة والواجهة بالإنجليزية.

## Disclaimer
Unofficial SPLE-style practice material, not affiliated with or endorsed by SCFHS.
Educational scientific content that does not replace consulting specialists.
المادة علمية ولا تغني عن استشارة المتخصصين.

## License
Code (`scripts/`): PolyForm Noncommercial 1.0.0, see `LICENSE`. Everything else: CC BY-NC-SA 4.0, see `LICENSE-CONTENT.md`.
Version 1.1, 2026-12-22. Copyright (c) 2026 Mohamed M. Abdel-Daim. No commercial use.
