#!/bin/bash
# macOS launcher: double-click in Finder (opens Terminal). The real steps live in
# execute.sh so Linux and macOS share one script. Keep LF line endings and the
# executable bit; .gitattributes and app/tests/test_launcher.py enforce both.
cd "$(dirname "$0")" || exit 1
bash ./execute.sh
status=$?
# Keep the Terminal window open so the messages can be read (the .bat does the same with "pause").
echo
read -r -p "Press Enter to close this window..." _
exit $status
