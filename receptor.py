import base64
import binascii
import os
from fastapi import BackgroundTasks, FastAPI, Header, HTTPException
from pydantic import BaseModel
from dotenv import load_dotenv

from sync_core import (
    ARQUIVO_RECEBIDO,
    NOME_AGENDA_GOOGLE,
    conectar_google_calendar,
    extrair_escala,
    limpar_arquivo,
    obter_ou_criar_agenda,
    sincronizar_eventos,
)

load_dotenv()

app = FastAPI(title="Receptor Escala CX - Nuvem")
WEBHOOK_SECRET = os.getenv("WEBHOOK_SECRET", "")


class PayloadPlanilha(BaseModel):
    nome_arquivo: str = "Escala CX - 2026.xlsx"
    conteudo_base64: str


@app.get("/")
def health_check():
    return {"status": "online", "servico": "Escala CX Sync"}


def processar_sincronizacao(caminho_xlsx: str):
    try:
        escala = extrair_escala(caminho_xlsx)
        print(f"Dias lidos na escala: {len(escala)}")
        servico = conectar_google_calendar()
        id_agenda = obter_ou_criar_agenda(servico, NOME_AGENDA_GOOGLE)
        sincronizar_eventos(servico, id_agenda, escala)
    finally:
        limpar_arquivo(caminho_xlsx)


@app.post("/webhook/escala")
def receber_escala(
    payload: PayloadPlanilha,
    background_tasks: BackgroundTasks,
    x_api_key: str | None = Header(default=None),
):
    if not WEBHOOK_SECRET or x_api_key != WEBHOOK_SECRET:
        raise HTTPException(status_code=401, detail="Chave inválida")

    b64_limpo = payload.conteudo_base64.split(",")[-1].strip()
    try:
        bytes_xlsx = base64.b64decode(b64_limpo, validate=True)
    except (binascii.Error, ValueError) as exc:
        raise HTTPException(status_code=400, detail="Base64 inválido") from exc

    with open(ARQUIVO_RECEBIDO, "wb") as f:
        f.write(bytes_xlsx)

    background_tasks.add_task(processar_sincronizacao, ARQUIVO_RECEBIDO)
    return {"status": "ok", "mensagem": "Planilha recebida e sincronização iniciada"}
