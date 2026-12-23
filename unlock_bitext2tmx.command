#!/bin/bash
cd "$(dirname "$0")"

echo "Desbloquejant Bitext2TMX.app..."
xattr -dr com.apple.quarantine Bitext2TMX.app

echo "Fet! Ja pots obrir Bitext2TMX.app amb normalitat."
read -p "Prem Intro per tancar..."