import io
import os
import pandas as pd
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]


def autenticar_drive():
    """Autentica no Google Drive e salva token.json para usos futuros."""
    creds = None
    if os.path.exists("token.json"):
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists("credentials.json"):
                raise FileNotFoundError(
                    "Arquivo 'credentials.json' não encontrado na pasta do projeto."
                )
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0)

        with open("token.json", "w") as token:
            token.write(creds.to_json())

    return build("drive", "v3", credentials=creds)


def listar_conteudo_pasta(service, pasta_id="root"):
    """Lista pastas, planilhas (.xlsx, .xls, Google Sheets) e arquivos .xml dentro de uma pasta do Drive."""
    query = (
        f"'{pasta_id}' in parents and trashed=false and ("
        "mimeType='application/vnd.google-apps.folder' or "
        "mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' or "
        "mimeType='application/vnd.ms-excel' or "
        "mimeType='application/vnd.google-apps.spreadsheet' or "
        "mimeType='text/xml' or "
        "mimeType='application/xml' or "
        "name contains '.xml'"
        ")"
    )

    itens = []
    page_token = None
    while True:
        resposta = service.files().list(
            q=query,
            pageSize=100,
            fields="nextPageToken, files(id, name, mimeType)",
            pageToken=page_token
        ).execute()
        itens.extend(resposta.get("files", []))
        page_token = resposta.get("nextPageToken")
        if not page_token:
            break

    # Ordena: pastas primeiro, depois arquivos (ambos em ordem alfabética)
    pastas = sorted(
        [i for i in itens if i["mimeType"] == "application/vnd.google-apps.folder"],
        key=lambda x: x["name"].lower()
    )
    arquivos = sorted(
        [i for i in itens if i["mimeType"] != "application/vnd.google-apps.folder"],
        key=lambda x: x["name"].lower()
    )
    return pastas, arquivos


def baixar_planilha_como_df(service, arquivo):
    """Baixa uma planilha (.xlsx, .xls, Google Sheets) ou .xml do Drive direto para a memória como DataFrame."""
    file_id = arquivo["id"]
    mime_type = arquivo["mimeType"]
    nome = arquivo["name"].lower()

    if mime_type == "application/vnd.google-apps.spreadsheet":
        request = service.files().export_media(
            fileId=file_id,
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        request = service.files().get_media(fileId=file_id)

    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()

    buffer.seek(0)

    # Se for XML, lê com read_xml; caso contrário, lê como Excel
    if mime_type in ("text/xml", "application/xml") or nome.endswith(".xml"):
        return pd.read_xml(buffer)
    return pd.read_excel(buffer)