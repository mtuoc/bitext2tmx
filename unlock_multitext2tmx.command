#!/bin/bash
cd "$(dirname "$0")"

echo "Desbloquejant MultiText2TMX.app..."
xattr -dr com.apple.quarantine MultiText2TMX.app

echo "Fet! Ja pots obrir MultiText2TMX.app amb normalitat."
read -p "Prem Intro per tancar..."