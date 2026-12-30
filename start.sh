#!/usr/bin/env bash
# Executa a carga SINAPI completa: pede usuário/senha, obtém o token JWT
# e roda os cinco scripts na ordem de integridade referencial.
set -euo pipefail

BASE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
# O mesmo endereço vale para o login e para os scripts
export OBRADORIA_API_BASE="${OBRADORIA_API_BASE:-${API_BASE:-http://localhost:8891}}"
API_BASE="${OBRADORIA_API_BASE%/}"
# Interpretador com as dependências (ex.: PYTHON=/caminho/do/venv/bin/python ./start.sh)
PYTHON="${PYTHON:-python3}"

for cmd in "$PYTHON" curl jq; do
  command -v "$cmd" >/dev/null || { echo "Erro: '$cmd' não encontrado." >&2; exit 1; }
done

if ! "$PYTHON" -c "import pandas, requests, openpyxl" 2>/dev/null; then
  echo "Erro: dependências ausentes. Rode: pip install -r requirements.txt, ou aponte PYTHON para um venv que as tenha." >&2
  exit 1
fi

if ! ls "$BASE_DIR"/excels/*.xlsx >/dev/null 2>&1; then
  echo "Erro: nenhuma planilha .xlsx em $BASE_DIR/excels/" >&2
  exit 1
fi

HOST="$("$PYTHON" -c 'import sys, urllib.parse; print(urllib.parse.urlparse(sys.argv[1]).hostname or "")' "$API_BASE")"
case "$HOST" in
  localhost|127.0.0.1|::1) ;;
  *)
    [[ "$API_BASE" == https://* ]] || { echo "Erro: host remoto só por https." >&2; exit 1; }
    read -r -p "A carga vai para $HOST. Digite o host para confirmar: " CONFIRMACAO
    [[ -n "$HOST" && "$CONFIRMACAO" == "$HOST" ]] || { echo "Cancelado." >&2; exit 1; }
    export OBRADORIA_CONFIRMAR_HOST="$HOST"
    ;;
esac

read -r -p "E-mail: " EMAIL
read -r -s -p "Senha: " SENHA
echo

# JSON montado pelo jq para escapar caracteres especiais; a senha não vai na linha de comando do curl
RESPOSTA=$(jq -n --arg email "$EMAIL" --arg senha "$SENHA" '{email: $email, senha: $senha}' \
  | curl -s -X POST "$API_BASE/api/auth/login" \
      -H "Content-Type: application/json" \
      --data-binary @-) || { echo "Erro: backend inacessível em $API_BASE" >&2; exit 1; }
unset SENHA

TOKEN=$(jq -r '.token // empty' <<<"$RESPOSTA" 2>/dev/null || true)
if [[ -z "$TOKEN" ]]; then
  echo "Erro: login falhou (credenciais inválidas ou backend fora do ar)." >&2
  exit 1
fi
export OBRADORIA_TOKEN="$TOKEN"
echo "Login realizado."

SCRIPTS=(
  insumo-scraping.py
  composicao-scraping.py
  preco-insumo-scraping.py
  preco-composicao-scraping.py
  itens-composicao-scraping.py
)

for script in "${SCRIPTS[@]}"; do
  echo
  echo "==> $script"
  "$PYTHON" "$BASE_DIR/$script" || { echo "Erro em $script; interrompendo (a ordem importa)." >&2; exit 1; }
done

echo
echo "Carga concluída."
