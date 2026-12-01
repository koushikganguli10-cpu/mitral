# Life Science MCQ Practice — 44 Slide Presentation

Competitive-exam-style practice deck: **one Bengali MCQ per slide**, each with four options (A–D),
a visual suggestion, and one exam-relevant extra fact. Built for a 20–30 second per-question
attempt window before the explanation.

## Files
- `Life_Science_MCQ_Practice_44_Slides.pptx` — the deck (47 slides):
  1 title slide + 44 question slides + answer key + editorial review slide.
- `build_deck.py` — generator script (`pip install python-pptx`, then `python3 build_deck.py`).

## Deck structure
- Sections (color-coded in the slide header):
  1. Cell Biology, Chemistry and Cell Organelles (Q1–Q23)
  2. Biomolecules and Human Physiology (Q24–Q37)
  3. Cell Structure and Cell Division (Q38–Q44)
- Every question slide carries: the MCQ with A–D options, a "চিত্রের পরামর্শ" panel (image/diagram
  suggestion) and an "অতিরিক্ত তথ্য" panel.
- **Speaker notes** on every question slide contain the correct answer, a short explanation hook,
  and teacher/editorial notes for flagged questions.

## Editorial handling of flagged source questions
| Slide | Issue | Handling |
| ----- | ----- | -------- |
| 6 | P-L-P terminology | Robertson's unit-membrane-model wording retained; note in speaker notes |
| 10 | Question wording | Answer keyed to printed question (মাইটোকন্ড্রিয়া); verify against original page |
| 21 | Monosaccharide statements | Blood carries glucose (not galactose) as monosaccharide; note added |
| 28 | Arachidonic acid | Conditional essentiality explained in notes |
| 29 | Multiple correct options | Rewritten as "পিরিমিডিন ক্ষারক নয়" (answer: অ্যাডেনিন) |
| 35 | Vitamin function | Keyed per source (ভিটামিন E); verification note added |
| 40 | Cell plate formation | Golgi-vesicle role stated explicitly |

Bengali text uses the `Nirmala UI` font (bundled with Windows; PowerPoint substitutes a Bengali
font automatically on other systems).
