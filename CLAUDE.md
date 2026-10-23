# Instructions for AI agents

This repo builds a Python script (OR-Tools CP-SAT, pandas, openpyxl) that schedules university ambassadors for tours, front desks and check-in.

**Before doing anything, read `PRD.md` in full.** It is the source of truth for rules, assumptions, open questions, backlog and working agreements.

Key points:
- Do not invent or change scheduling rules. If something is unclear, add it to Section 6 of `PRD.md` as an open question and ask the user.
- Never commit real ambassador data. Real files go in `data/` (git-ignored). Fake samples go in `samples/`.
- Work on a branch per backlog item, claim the item in `PRD.md` Section 10, keep changes small, and update `PRD.md` (status, assumptions, changelog) in the same commit as the code.
- Never relax a hard rule to make a schedule fit; report the conflict in the Problems tab instead.
- Run `python prototype_scheduler.py` (and the tests, once they exist) before finishing, and state which rule IDs (R1 to R14) you touched.
