import json
import os
import tempfile
from datetime import date, timedelta
import openpyxl
from dotenv import load_dotenv

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

load_dotenv()

PASTA_BASE = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_CREDENTIALS = os.path.join(PASTA_BASE, "credentials.json")
ARQUIVO_TOKEN = os.path.join(PASTA_BASE, "token.json")
ARQUIVO_RECEBIDO = os.path.join(tempfile.gettempdir(), "escala_recebida.xlsx")

NOME_COLABORADOR = os.getenv("NOME_COLABORADOR", "Alvaro Dos Santos Alves")
NOME_AGENDA_GOOGLE = os.getenv("NOME_AGENDA_GOOGLE", "Escala de Trabalho")
TIMEZONE = os.getenv("TIMEZONE", "America/Sao_Paulo")
SCOPES = ["https://www.googleapis.com/auth/calendar"]

MESES_PT = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro",
}
NOME_PARA_NUM = {v.lower(): k for k, v in MESES_PT.items()}


def ler_escala_aba(wb, mes_alvo: int, ano_alvo: int, colaborador: str = NOME_COLABORADOR) -> dict:
    """Retorna dicionário { 'YYYY-MM-DD': {'status': '18', 'horario': '18:00'} }.
    Em regra, lê apenas o mes_alvo; a única exceção é Dezembro (12), que pode
    incluir os primeiros dias de Janeiro (1) do ano seguinte.
    """
    nome_aba = MESES_PT[mes_alvo]
    aba_encontrada = None
    for sheet in wb.sheetnames:
        if sheet.strip().lower() == nome_aba.lower():
            aba_encontrada = wb[sheet]
            break

    if not aba_encontrada:
        return {}

    ws = aba_encontrada
    linha_colab = None
    for row in range(1, ws.max_row + 1):
        valor_a = str(ws.cell(row=row, column=1).value or "").strip()
        if colaborador.lower() in valor_a.lower():
            linha_colab = row
            break

    if not linha_colab:
        print(f"Aviso: '{colaborador}' não encontrado na aba '{nome_aba}'.")
        return {}

    linha_dias = None
    for r in range(linha_colab - 1, max(1, linha_colab - 15), -1):
        for c in range(2, ws.max_column):
            if ws.cell(row=r, column=c).value == 1 and ws.cell(row=r, column=c + 1).value == 2:
                linha_dias = r
                break
        if linha_dias:
            break

    if not linha_dias:
        print(f"Aviso: cabeçalho de dias não encontrado na aba '{nome_aba}'.")
        return {}

    valor_b = str(ws.cell(row=linha_colab, column=2).value or "").strip()
    horario_coluna_b = valor_b if "-" in valor_b and ":" in valor_b else ""

    linha_meses = linha_dias - 2
    resultado = {}
    mes_corrente = mes_alvo
    ano_corrente = ano_alvo

    for col in range(2, ws.max_column + 1):
        dia_num = ws.cell(row=linha_dias, column=col).value
        if not isinstance(dia_num, (int, float)) or int(dia_num) != dia_num:
            continue
        dia_int = int(dia_num)

        mudou_pelo_cabecalho = False
        if linha_meses >= 1:
            cabecalho_mes = str(ws.cell(row=linha_meses, column=col).value or "").strip().lower()
            if cabecalho_mes in NOME_PARA_NUM:
                novo_mes = NOME_PARA_NUM[cabecalho_mes]
                if novo_mes != mes_corrente:
                    if novo_mes < mes_corrente and mes_corrente == 12:
                        ano_corrente += 1
                    mes_corrente = novo_mes
                    mudou_pelo_cabecalho = True

        if not mudou_pelo_cabecalho and dia_int == 1 and resultado:
            ultima_data = date.fromisoformat(max(resultado.keys()))
            if ultima_data.day >= 25:
                if mes_corrente == 12:
                    mes_corrente = 1
                    ano_corrente += 1
                else:
                    mes_corrente += 1

        # Única exceção: aba de Dezembro (12) pode incluir dias iniciais de Janeiro (1) do ano seguinte
        excecao_dezembro_para_jan = (mes_alvo == 12 and mes_corrente == 1)

        if mes_corrente != mes_alvo and not excecao_dezembro_para_jan:
            if resultado:
                break
            continue

        ano_efetivo = (ano_alvo + 1) if (mes_alvo == 12 and mes_corrente == 1) else ano_corrente

        raw_val = ws.cell(row=linha_colab, column=col).value
        if raw_val is None or str(raw_val).strip() == "":
            continue

        status = str(int(raw_val)) if isinstance(raw_val, float) and raw_val.is_integer() else str(raw_val).strip()

        if horario_coluna_b:
            horario_dia = horario_coluna_b
        elif status.isdigit():
            hora_num = int(status)
            horario_dia = f"{hora_num:02d}:00"
        else:
            horario_dia = "17:00 - 01:21"

        try:
            data_iso = date(ano_efetivo, mes_corrente, dia_int).isoformat()
        except ValueError:
            continue

        resultado[data_iso] = {
            "status": status,
            "horario": horario_dia,
        }

    return resultado


def extrair_escala(caminho_xlsx: str, colaborador: str = NOME_COLABORADOR) -> dict:
    wb = openpyxl.load_workbook(caminho_xlsx, data_only=True)
    hoje = date.today()
    mes1, ano1 = hoje.month, hoje.year
    mes2 = 1 if mes1 == 12 else mes1 + 1
    ano2 = ano1 + 1 if mes1 == 12 else ano1

    dados = ler_escala_aba(wb, mes1, ano1, colaborador)
    dados_prox = ler_escala_aba(wb, mes2, ano2, colaborador)

    for data_iso, info in dados_prox.items():
        if info and info.get("status"):
            dados[data_iso] = info

    wb.close()
    return dados


def _carregar_token_info(token_especifico=None) -> dict | None:
    if isinstance(token_especifico, dict):
        return token_especifico
    if isinstance(token_especifico, str) and token_especifico.strip():
        return json.loads(token_especifico.strip())

    token_env = os.getenv("GOOGLE_TOKEN_JSON", "").strip()
    if token_env:
        return json.loads(token_env)
    return None


def conectar_google_calendar(token_especifico=None):
    creds = None
    token_info = _carregar_token_info(token_especifico)
    creds_env = os.getenv("GOOGLE_CREDENTIALS_JSON", "").strip()

    if token_info:
        creds = Credentials.from_authorized_user_info(token_info, SCOPES)
    elif token_especifico is None and os.path.exists(ARQUIVO_TOKEN):
        creds = Credentials.from_authorized_user_file(ARQUIVO_TOKEN, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
            if token_info is None and os.path.exists(ARQUIVO_TOKEN):
                with open(ARQUIVO_TOKEN, "w", encoding="utf-8") as token_file:
                    token_file.write(creds.to_json())
        else:
            if creds_env:
                flow = InstalledAppFlow.from_client_config(json.loads(creds_env), SCOPES)
            else:
                flow = InstalledAppFlow.from_client_secrets_file(ARQUIVO_CREDENTIALS, SCOPES)
            creds = flow.run_local_server(port=0)
            if token_info is None:
                with open(ARQUIVO_TOKEN, "w", encoding="utf-8") as token_file:
                    token_file.write(creds.to_json())

    return build("calendar", "v3", credentials=creds)


def obter_ou_criar_agenda(service, nome_agenda: str, timezone: str = TIMEZONE) -> str:
    calendars = service.calendarList().list().execute().get("items", [])
    for cal in calendars:
        if cal.get("summary") == nome_agenda:
            return cal["id"]

    criada = service.calendars().insert(body={
        "summary": nome_agenda,
        "timeZone": timezone,
        "description": "Escala sincronizada automaticamente da planilha CX.",
    }).execute()
    return criada["id"]


def montar_corpo_evento(data_iso: str, info: dict, timezone: str = TIMEZONE) -> dict:
    status = info["status"].upper()
    horario = info["horario"]

    folgas = {
        "F": "Folga (F)",
        "FF": "Folga Dupla / Feriado (FF)",
        "BH": "Folga Banco de Horas (BH)",
        "FÉRIAS": "Férias",
        "FERIAS": "Férias",
    }

    if status in folgas:
        data_fim = (date.fromisoformat(data_iso) + timedelta(days=1)).isoformat()
        return {
            "summary": folgas[status],
            "description": f"Status na escala: {info['status']}",
            "start": {"date": data_iso},
            "end": {"date": data_fim},
            "colorId": "11",
            "transparency": "transparent",
            "extendedProperties": {"private": {"origem": "escala_cx_sync", "data_ref": data_iso}},
        }

    partes = [p.strip() for p in horario.split("-")]
    hora_ini = partes[0] if len(partes) >= 1 and ":" in partes[0] else "17:00"
    return {
        "summary": f"Trabalho ({horario})",
        "description": f"Turno na escala: {info['status']} | Horário: {horario}",
        "start": {"dateTime": f"{data_iso}T{hora_ini}:00", "timeZone": timezone},
        "end": {"dateTime": f"{data_iso}T23:59:00", "timeZone": timezone},
        "colorId": "2",
        "reminders": {"useDefault": False, "overrides": [{"method": "popup", "minutes": 60}]},
        "extendedProperties": {"private": {"origem": "escala_cx_sync", "data_ref": data_iso}},
    }


def sincronizar_eventos(service, calendar_id: str, escala: dict, timezone: str = TIMEZONE):
    if not escala:
        print("Nenhum dado encontrado na planilha para sincronizar. Remoção cancelada por segurança.")
        return

    datas_ordenadas = sorted(escala.keys())
    time_min = f"{datas_ordenadas[0]}T00:00:00Z"
    data_limite = (date.fromisoformat(datas_ordenadas[-1]) + timedelta(days=60)).isoformat()
    time_max = f"{data_limite}T23:59:59Z"

    existentes_resp = service.events().list(
        calendarId=calendar_id,
        timeMin=time_min,
        timeMax=time_max,
        privateExtendedProperty="origem=escala_cx_sync",
        singleEvents=True,
        maxResults=250,
    ).execute()

    eventos_atuais = {}
    removidos = 0

    for ev in existentes_resp.get("items", []):
        data_ref = ev.get("extendedProperties", {}).get("private", {}).get("data_ref")
        if data_ref:
            # Só remove eventos ausentes se estiverem dentro do intervalo já lido na planilha
            if data_ref not in escala and data_ref <= datas_ordenadas[-1]:
                service.events().delete(calendarId=calendar_id, eventId=ev["id"]).execute()
                removidos += 1
            else:
                eventos_atuais[data_ref] = ev

    criados, atualizados = 0, 0
    for data_iso, info in escala.items():
        corpo = montar_corpo_evento(data_iso, info, timezone=timezone)
        if data_iso in eventos_atuais:
            ev_antigo = eventos_atuais[data_iso]
            if (
                ev_antigo.get("summary") != corpo["summary"]
                or ev_antigo.get("description") != corpo["description"]
            ):
                service.events().update(
                    calendarId=calendar_id,
                    eventId=ev_antigo["id"],
                    body=corpo,
                ).execute()
                atualizados += 1
        else:
            service.events().insert(calendarId=calendar_id, body=corpo).execute()
            criados += 1

    print(f"Sincronização concluída! Criados: {criados} | Atualizados: {atualizados} | Removidos: {removidos}")


def obter_lista_colaboradores() -> list[dict]:
    raw_lista = os.getenv("COLABORADORES_JSON", "").strip()
    if raw_lista:
        parsed = json.loads(raw_lista)
        if isinstance(parsed, list) and parsed:
            return parsed

    return [
        {
            "nome_planilha": NOME_COLABORADOR,
            "nome_agenda": NOME_AGENDA_GOOGLE,
            "timezone": TIMEZONE,
            "token_json": None,
        }
    ]


def sincronizar_todos_colaboradores(caminho_xlsx: str):
    colaboradores = obter_lista_colaboradores()
    for colab in colaboradores:
        nome_planilha = (colab.get("nome_planilha") or "").strip()
        nome_agenda = (colab.get("nome_agenda") or NOME_AGENDA_GOOGLE).strip()
        timezone = (colab.get("timezone") or TIMEZONE).strip()
        token_colab = colab.get("token_json")

        if not nome_planilha:
            print("Aviso: entrada de colaborador sem 'nome_planilha', pulando.")
            continue

        print(f"--- Processando colaborador: {nome_planilha} ---")
        try:
            escala = extrair_escala(caminho_xlsx, colaborador=nome_planilha)
            print(f"[{nome_planilha}] Dias lidos na escala: {len(escala)}")
            if not escala:
                continue
            servico = conectar_google_calendar(token_especifico=token_colab)
            id_agenda = obter_ou_criar_agenda(servico, nome_agenda, timezone=timezone)
            sincronizar_eventos(servico, id_agenda, escala, timezone=timezone)
        except Exception as exc:
            print(f"Erro ao sincronizar '{nome_planilha}': {exc}")


def limpar_arquivo(caminho: str = ARQUIVO_RECEBIDO):
    if os.path.exists(caminho):
        os.remove(caminho)
        print(f"Arquivo temporário removido: {caminho}")
