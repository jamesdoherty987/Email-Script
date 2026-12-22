#!/bin/zsh
# Daily round-2 send, run by launchd at 10:00 on 23-25 Dec 2026.
# After 25 Dec it removes its own launchd job.
cd /Users/jamesdoherty/Projects/SponsorshipEmailScript || exit 1
LABEL=ie.studentpadel.limerick2-send
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
if [[ $(date +%Y%m%d) -gt 20261225 ]]; then
  launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null; rm -f "$PLIST"; exit 0
fi
echo "=== $(date)" >> scheduled_send.log
.venv/bin/python sponsor_outreach_limerick_2.py --send >> scheduled_send.log 2>&1
if [[ $(date +%Y%m%d) -ge 20261225 ]]; then
  rm -f "$PLIST"; launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null
fi
