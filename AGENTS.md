# Repository Guidelines

## Project Overview
This repository generates mock group-chat datasets in both Chinese and English, exported to Excel files for testing/demo use.

## Project Structure & Module Organization
- `chat_generator.py`: Chinese dataset generator (1000 rows).
- `chat_generator_en.py`: English dataset generator (1000 rows).
- `resources/`: placeholder topic asset folders (`gaming/`, `coding/`, `economy_web3/`, `daily/`).
- `chat_history_1000.xlsx`: generated Chinese output (do not edit manually).
- `chat_history_1000_en.xlsx`: generated English output (do not edit manually).
- `chat_history_1000.txt`: legacy/generated artifact (optional).

If logic grows significantly, split helper functions into a `src/` package. Otherwise keep generation logic in current script files for simplicity.

## Build, Test, and Development Commands
- `python3 -m pip install openpyxl`  
  Install Excel dependency.
- `python3 chat_generator.py`  
  Generate Chinese chat data to `chat_history_1000.xlsx`.
- `python3 chat_generator_en.py`  
  Generate English chat data to `chat_history_1000_en.xlsx`.
- `python3 - <<'PY' ... PY`  
  Run ad-hoc validation scripts (headers, row count, time range, image message count).

There is no separate build step.

## Coding Style & Naming Conventions
- Follow Python 3 + PEP 8, 4-space indentation.
- Use `snake_case` for variables/functions, `UPPER_CASE` for constants.
- Keep topic keys stable: `gaming`, `coding`, `travel`, `daily`.
- Keep helper functions small and deterministic where possible.
- Keep user-facing image message prefixes explicit:
  - Chinese: `发送了一张图片: ...`
  - English: `Sent an image: ...`

## Data Rules (Must Keep)
For both generators:

1. Header must be exactly: `msg_id`, `time`, `user`, `content`.
2. Default output size is `1000` rows.
3. `msg_id` must be continuous `1..1000`.
4. Timestamp range must be `2026-03-05 08:00:00` to `2026-03-05 23:59:59`.
5. Exactly `20` image-description messages per file (`5` per topic).
6. Avoid consecutive messages from the same user.

## Content Safety Requirements
All generated text (topic lines + image descriptions + quick replies) must avoid:

1. Political discussion or political stance content.
2. Racism, ethnic slurs, or discriminatory language.
3. Malicious personal attacks, harassment, or hate speech.
4. Other highly sensitive or discomforting topics (e.g., explicit violence/sexual assault/extremism).

When modifying corpora, validate both source pools and generated XLSX outputs using keyword/rule checks plus manual spot review.

## Testing Guidelines
No formal test suite exists yet. Minimum validation after any content or logic change:

1. Run both generators.
2. Confirm output files exist.
3. Confirm header correctness.
4. Confirm row count and `msg_id` range.
5. Confirm timestamp boundaries.
6. Confirm exactly `20` image-description rows in each output.
7. Confirm content-safety requirements above.

For non-trivial logic changes, add `pytest` tests under `tests/` (for example `test_timestamp_range.py`, `test_image_count.py`).

## Commit & Pull Request Guidelines
No reliable local git history is guaranteed in this folder. Use:

- Conventional Commits (`feat:`, `fix:`, `refactor:`, `docs:`).
- Small, focused commits with clear intent.
- PR description should include:
  - purpose,
  - behavior changes,
  - validation steps,
  - sample generated rows or screenshots when output format/content changes.
