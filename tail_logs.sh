#!/usr/bin/env bash
set -euo pipefail

mkdir -p logs

latest_log="$(ls -t logs/server*.log 2>/dev/null | head -n 1 || true)"
if [ -z "${latest_log}" ]; then
  echo "No server log file found in ./logs yet."
  echo "Start the service first, or use: docker logs -f --tail=200 atw-doc-compare"
  exit 1
fi

echo "Tailing ${latest_log}"
tail -n 200 -f "${latest_log}"
