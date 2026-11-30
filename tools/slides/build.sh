#!/bin/zsh
# Rebuild the slides and the presentation script so they always match.
#   1. deck.js      -> presentation/Presentation_SecureSign_N05_G05.pptx
#   2. animate.py   -> entrance animations + transitions
#   3. make_script  -> reads the deck (onscreen.py), checks the script covers every on-screen item,
#                      writes the .docx and notes.json
#   4. deck.js again so the speaker notes contain the final script
set -e
cd "${0:A:h}"
DECK=../../presentation/Presentation_SecureSign_N05_G05.pptx
export NODE_PATH="$PWD/node_modules"
node deck.js && python3 animate.py "$DECK" >/dev/null
python3 make_script.py
node deck.js && python3 animate.py "$DECK" >/dev/null
echo "Slides and script rebuilt."
