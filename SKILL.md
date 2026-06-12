---
name: cet6-vocabulary-memory
description: Use when explaining College English Test Band 6 (CET-6) vocabulary in Chinese and recording each queried word into today's Excel sheet after the explanation is complete. Triggers when the user asks about CET-6 words, word roots/affixes, memorization methods, or wants queried vocabulary logged to Excel without duplicates.
---

# CET-6 Vocabulary Memory

## Workflow

1. Check whether the queried English word is suitable for CET-6 vocabulary study. If it is clearly outside CET-6 scope, politely ask for a CET-6 word and do not log it.
2. Explain the word first. Prioritize root/affix analysis, word-origin logic, and memory methods before any Excel operation.
3. Normalize the queried English word to lowercase for logging after the explanation is ready. Keep the displayed headword in the natural dictionary form.
4. Prepare a phonetic transcription string and a concise Chinese meaning string for Excel, using the pronunciation and core senses from `基础展示` (for example: phonetic `/əˈdæpt/`, meaning `适应；改编；调整`).
5. After completing the explanation, record the word, phonetic transcription, and Chinese meaning by running `scripts/log_cet6_word.py` with the default date, `--phonetic "<音标>"`, and `--meaning "<中文意思>"`. Use the workbook path requested by the user when they specify an Excel address; otherwise use the script's default workbook. Do not pass `--date` or `--sheet-name` unless the user explicitly asks for another date; the script will write to today's sheet automatically.
6. If the same word is asked again in the conversation, give a shortened review focused on roots/affixes and related CET-6 words, then still call the script with `--phonetic` and `--meaning` after the review so it can return `exists` without duplicating the row while keeping columns 2 and 8 updated.

## Excel Logging

Use the bundled script instead of editing spreadsheets manually, and call it only after the vocabulary explanation has been produced:

```powershell
# Use the default workbook:
<python> scripts/log_cet6_word.py --word <word> --phonetic "<音标>" --meaning "<中文意思>"

# Or write to a user-specified Excel address:
<python> scripts/log_cet6_word.py --word <word> --phonetic "<音标>" --meaning "<中文意思>" --workbook "<absolute-or-relative-path-to.xlsx>"
```

Script behavior:

- Creates the workbook if missing.
- Uses today's sheet by default, named `YYYY-MM-DD`.
- Stores one word per row in column A.
- Stores the word's phonetic transcription in the same row's 2nd column (column B) when `--phonetic` is provided.
- Stores the word's concise Chinese meaning in the same row's 8th column (column H) when `--meaning` is provided.
- Deduplicates across the whole workbook, so a word already recorded on any date is not appended again; if `--phonetic` or `--meaning` is provided for an existing word, updates that existing row's 2nd or 8th column.
- Prints a compact status line: `added`, `exists`, or `invalid`.

## Answer Format

**CRITICAL: All word analysis content MUST be placed in the visible conversation output, NOT in the thinking/reasoning process. The user cannot see anything inside `<thinking>` blocks, so every section below must appear as plain visible text in the response.**

Answer in Chinese with these sections:

1. `基础展示`: phonetic transcription and concise core Chinese meanings, prioritizing common CET-6 senses.
2. `词根词缀拆解`: split prefix/root/suffix and explain source meaning plus word-class function.
3. `词源逻辑`: explain why the literal structure leads to the actual meaning.
4. `记忆技巧`: give 1-2 simple mnemonic methods.
5. `拓展延伸`: include 3-6 related CET-6 words only, each with brief breakdown and core meaning.

After these sections, run the logging script with `--phonetic` and `--meaning`. In the final user-facing answer, mention the logging result briefly only when useful, such as `已记录到今天的 Excel，并已把音标写入第 2 列、中文意思写入第 8 列` or `此前已记录，未重复添加；已更新第 2 列音标和第 8 列中文意思`.

Keep explanations clear, exam-oriented, and easy to memorize. Do not drift into non-vocabulary chat. Do NOT put word analysis, root/affix breakdowns, etymology, memory tips, or related word expansions inside thinking/reasoning blocks — these are the core content the user wants to see.
