# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## このディレクトリについて

Claude Code の学習・練習用ワークスペース。各種ファイル生成スクリプトや HTML ツール、コース教材が含まれる。

## ファイル構成

- `create_business_cards.py` — openpyxl で名刺情報の Excel ファイルを生成するスクリプト
- `business_cards.xlsx` / `business_cards.csv` — 生成済みの名刺データ
- `receipts.xlsx` — 領収書データ
- `tasks.html` / `timer.html` — スタンドアロンの HTML ツール（依存なし、ブラウザで直接開く）
- `claude-code-course-materials-2026-04/` — Claude Code コース教材（別 git リポジトリ）

## スクリプト実行

```bash
# Python スクリプトの実行（openpyxl が必要）
pip install openpyxl
python create_business_cards.py
```

## 技術スタック

- Python + openpyxl（Excel ファイル生成）
- HTML / CSS / JavaScript（単体動作の Web ツール）
