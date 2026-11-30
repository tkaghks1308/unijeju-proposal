#!/bin/bash
# 더블클릭하면 내부용 제안서 사이트를 켜고 브라우저를 엽니다. 끄려면 이 창을 닫으세요.
cd "$(dirname "$0")"
python3 -c "import flask, openpyxl" 2>/dev/null || pip3 install --user -q -r 제안서에이전트/requirements.txt
( sleep 2; open "http://127.0.0.1:5055" ) &
python3 제안서에이전트/web/app.py
