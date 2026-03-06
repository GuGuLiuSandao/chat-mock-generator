# Bilingual Chat Mock Generator

A lightweight Python generator for mock group-chat datasets in **Chinese** and **English**.

## Features
- Generate time-ordered chat history with `1000` messages by default.
- Two generators:
  - `chat_generator.py` (Chinese)
  - `chat_generator_en.py` (English)
- Topic-based corpus with stable keys: `gaming`, `coding`, `travel`, `daily`.
- Exactly `20` image-description messages per output (`5` per topic).
- Export to Excel (`.xlsx`) with consistent schema.

## Requirements
- Python 3.8+
- `openpyxl`

Install dependency:

```bash
python3 -m pip install openpyxl
```

## Quick Start
Generate Chinese data:

```bash
python3 chat_generator.py
```

Output: `chat_history_1000.xlsx`

Generate English data:

```bash
python3 chat_generator_en.py
```

Output: `chat_history_1000_en.xlsx`

## Output Schema
Each workbook contains one sheet: `chat_history`  
Columns:
- `msg_id`
- `time`
- `user`
- `content`

## Default Data Constraints
- `msg_id`: continuous `1..1000`
- time range: `2026-03-05 08:00:00` to `2026-03-05 23:59:59`
- image-description rows: exactly `20`
- no consecutive messages from the same user

## Content Safety
The corpus is designed to avoid:
- political discussion/stances
- racism or discriminatory language
- malicious personal attacks
- highly sensitive/discomforting topics

If you modify text pools, re-run generation and review outputs.

## Customization
You can edit these sections in each script:
- `topics`
- `image_description_pool`
- `user_topic_map`
- `quick_replies`

Keep topic keys and mappings aligned to avoid runtime errors.
