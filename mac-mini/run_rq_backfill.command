#!/bin/bash
# Backfill: builds and downloads the Cash Audit Trail for each date given (default: 12/04), then today's normal "Yesterday" pull.
# Usage from Terminal: ~/rq-pull/run_rq_backfill.command 2026-12-04 2026-12-05
cd ~/rq-pull
DATES="${@:-2026-12-04}"
for d in $DATES; do
  RQ_DATE=$d ./node/bin/node pull_cash_audit.js >> ~/Library/Logs/rq-pull.out 2>&1 && echo "Backfill $d done" || echo "Backfill $d failed - see ~/Library/Logs/rq-pull.log"
done
RQ_NOW=1 ./node/bin/node pull_cash_audit.js >> ~/Library/Logs/rq-pull.out 2>&1 && echo "Yesterday pull done" || echo "Yesterday pull failed"
