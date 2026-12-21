#!/bin/bash
# =============================================================
#  MENGHINI Bot - Setup automatico per Oracle Cloud Always Free
#  Esegui questo script sulla VM appena creata
# =============================================================

set -e

echo "=========================================="
echo "  MENGHINI Bot - Setup Oracle Cloud"
echo "=========================================="
echo ""

# 1. Aggiornamento sistema
echo "[1/6] Aggiornamento sistema..."
sudo apt update -y && sudo apt upgrade -y

# 2. Installazione Python e Git
echo "[2/6] Installazione Python e Git..."
sudo apt install -y python3 python3-pip python3-venv git

# 3. Clonazione del repo
echo "[3/6] Clonazione repo..."
cd ~
if [ -d "Menghini-bot" ]; then
    echo "Repo gia' presente, faccio pull..."
    cd Menghini-bot
    git pull
else
    git clone https://github.com/misterferguson32-cpu/Menghini-bot.git
    cd Menghini-bot
fi

# 4. Creazione virtual environment e installazione dipendenze
echo "[4/6] Installazione dipendenze..."
python3 -m venv venv
source venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt

# 5. Creazione file di environment (l'utente dovra' inserire il token)
echo "[5/6] Configurazione environment..."
if [ ! -f ".env" ]; then
    cat > .env << 'EOF'
BOT_TOKEN=INSERISCI_IL_TUO_TOKEN_QUI
EOF
    echo "File .env creato. Modificalo con il tuo token: nano .env"
else
    echo "File .env gia' esistente."
fi

# 6. Creazione servizio systemd per mantenere il bot acceso 24/7
echo "[6/6] Configurazione servizio systemd..."

cat > /tmp/menghini-bot.service << EOF
[Unit]
Description=MENGHINI Bot Telegram
After=network.target

[Service]
Type=simple
User=$USER
WorkingDirectory=$HOME/Menghini-bot
EnvironmentFile=$HOME/Menghini-bot/.env
ExecStart=$HOME/Menghini-bot/venv/bin/python app.py
Restart=always
RestartSec=10

[Install]
WantedBy=multi-user.target
EOF

sudo mv /tmp/menghini-bot.service /etc/systemd/system/menghini-bot.service
sudo systemctl daemon-reload
sudo systemctl enable menghini-bot

echo ""
echo "=========================================="
echo "  SETUP COMPLETATO!"
echo "=========================================="
echo ""
echo "⚠️  IMPORTANTE: Inserisci il token del bot:"
echo "   nano ~/Menghini-bot/.env"
echo "   Sostituisci INSERISCI_IL_TUO_TOKEN_QUI con il tuo token"
echo "   Salva con Ctrl+O, esci con Ctrl+X"
echo ""
echo "Poi avvia il bot:"
echo "   sudo systemctl start menghini-bot"
echo ""
echo "Per controllare lo stato:"
echo "   sudo systemctl status menghini-bot"
echo ""
echo "Per vedere i log in tempo reale:"
echo "   journalctl -u menghini-bot -f"
echo ""
