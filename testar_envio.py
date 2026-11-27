import base64
import os
import urllib.request
import json
from dotenv import load_dotenv

load_dotenv()

ARQUIVO_TESTE = "teste.xlsx"  # coloque uma planilha .xlsx de teste aqui antes de rodar
URL = "http://127.0.0.1:8000/webhook/escala"
CHAVE = os.getenv("WEBHOOK_SECRET", "")

with open(ARQUIVO_TESTE, "rb") as f:
    b64 = base64.b64encode(f.read()).decode("utf-8")

payload = json.dumps({
    "nome_arquivo": ARQUIVO_TESTE,
    "conteudo_base64": b64,
}).encode("utf-8")

req = urllib.request.Request(
    URL,
    data=payload,
    headers={
        "Content-Type": "application/json",
        "X-API-Key": CHAVE,
    },
    method="POST",
)

with urllib.request.urlopen(req, timeout=15) as resp:
    print("Resposta do servidor:", resp.status, resp.read().decode("utf-8"))