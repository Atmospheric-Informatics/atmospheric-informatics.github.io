#!/bin/bash
# Double-click this file in Finder to preview the website locally.
# Finderでこのファイルをダブルクリックすると、サイトをローカルで確認できます。
# Close the Terminal window to stop. / 終了するにはターミナルのウィンドウを閉じてください。

cd "$(dirname "$0")" || exit 1

# Rebuild data/generated/members.csv and data/generated/offline.js from data/ (including members.xlsx).
# data/ の内容（members.xlsx を含む）から members.csv と offline.js を作り直します。
python3 scripts/build-offline.py || { echo; echo "Build failed / ビルドに失敗しました"; read -r -p "Press Enter to close / Enterで閉じる"; exit 1; }

PORT=8000
# If port 8000 is busy, try the next one. / 8000番ポートが使用中なら次の番号を使います。
while lsof -iTCP:$PORT -sTCP:LISTEN >/dev/null 2>&1; do
  PORT=$((PORT + 1))
done

echo
echo "Website running at / サイトのアドレス:  http://localhost:$PORT"
echo "Close this window (or press Ctrl+C) to stop. / 終了するにはこのウィンドウを閉じるか Ctrl+C を押してください。"
(sleep 1 && open "http://localhost:$PORT") &
python3 -m http.server "$PORT"
