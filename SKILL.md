---
name: abdel-daim-sple-quiz-skill
description: Build unofficial SPLE-style review question videos for any course from PowerPoint - topic-frequency matrix, 30 original verified English questions in two parts, automatic item checks, editable slides with a 5-second timer and explanations. Use for SPLE-style question sets or quiz videos.
---

# Abdel-Daim SPLE Quiz Skill

Created by Mohamed Abdel-Daim (Mohamed M. Abdel-Daim, Ph.D.)

> Explain all four, recall none.

Workflow: Intake → Patterns → Blueprint → Confidentiality → Write → Verify → Build → Record.

Long-form, horizontal videos only. English only. PowerPoint is the main output.

## 1. Intake
Ask for: subject and course name, syllabus or lecture list, target learners, exam date.

## 2. Patterns (research the style, never the questions)
- Use free, publicly visible sample sets only. No paid banks, no sign-up bypass, no recalled exam questions.

## 3. Blueprint
- Check the current SPLE blueprint, weights, format and passing score on the Saudi Commission
  for Health Specialties (SCFHS) website every time. Do not rely on remembered numbers.
- Build a topic-frequency matrix (topic, frequency, blueprint weight, course emphasis, question count = 30).
- The lecturer approves the matrix before writing.

## 4. Confidentiality (non-negotiable)
SCFHS candidates must keep exam content confidential and may not reproduce it from memory or share it.
- Never ask students or colleagues what appeared in an exam.
- Never use "recalled", "leaked" or "previous exam" collections, including in chat groups, even for
  topic frequency.
- Never copy items from the official SPLE practice test or any sample set.
- If a source claims to hold real exam questions, do not open or use it.
- Never describe the output as official, real or expected exam questions.

## 5. Write
Follow `references/question-writing.md`. Fill the sheet in the format of `examples/sample-questions.xlsx`.

## 6. Verify
Verify every answer and distractor against a documented reference. The lecturer approves all 30.

## 7. Build (Four-Reason Check first)
    python3 scripts/check_questions.py questions.xlsx
    python3 scripts/make_pptx.py questions.xlsx "Toxicology" --out decks

The check measures format only. It cannot judge scientific accuracy or difficulty.

## 8. Record (video in PowerPoint)
- Open the deck and review every slide for overflowing text.
- Record narration (Slide Show > Record). Question slide: read the stem only; the 5-second timer
  follows. Answer slide: read the speaker notes (why correct, why each option is wrong).
- File > Export > Create a Video. Keep recorded timings and narration.
  Check that the timer runs for 5 seconds after the stem is read; if the recording changed it,
  set the timer animation to start after the narration.
- The lowest 20% of the slide stays empty for subtitles.

### Approvals
Matrix, questions, video, cover, then publishing.
