#!/bin/zsh
cd "${0:A:h}"
/usr/bin/python3 -B server.py &
SERVER_PID=$!
trap 'kill $SERVER_PID 2>/dev/null' EXIT INT TERM
for attempt in {1..30}; do
  /usr/bin/curl -s "http://127.0.0.1:8765/" >/dev/null && break
  sleep 0.1
done
open "http://127.0.0.1:8765/"
wait $SERVER_PID
