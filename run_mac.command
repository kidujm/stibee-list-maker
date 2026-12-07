#!/bin/sh
cd "$(dirname "$0")"
if ! python3 -c "import tkinter, openpyxl" 2>/dev/null; then
  echo "python3에서 tkinter 또는 openpyxl을 찾지 못했습니다."
  echo "python.org에서 Python을 설치한 뒤 이 폴더에서 아래 명령을 실행해 주세요."
  echo "  python3 -m pip install -r requirements.txt"
  read -r _
  exit 1
fi
python3 list_maker.py
