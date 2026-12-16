#!/bin/bash
# Double-clic sur ce fichier : ouvre l'interface de tri des factures.
# Le terminal se referme aussitot, l'application continue de tourner.

cd "$(dirname "$0")" || exit 1

if [ ! -x ".venv/bin/python" ]; then
    osascript -e 'display dialog "L installation est incomplete.\n\nOuvrez le dossier du projet et suivez la notice d installation." buttons {"OK"} default button 1 with title "Tri Automatique des Factures" with icon caution'
    exit 1
fi

mkdir -p logs
nohup ./.venv/bin/python app_gui.py >> logs/interface.log 2>&1 &

# Laisse le temps a la fenetre de s'ouvrir avant de fermer le terminal.
sleep 2
exit 0
