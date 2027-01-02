#!/bin/sh
# Finance Database System - stop the hidden localhost server.
for pid in $(pgrep -f "python.*server\.py" 2>/dev/null); do
    kill "$pid" 2>/dev/null && echo "Stopped server (PID $pid)"
done
echo "Finance Database System stopped."
