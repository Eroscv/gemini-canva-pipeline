"""
Pipeline: Gemini (geração de imagem) -> Canva Autofill API (aplica texto/CTA no template)

Multi-cliente: o Brand Template ID e os nomes dos Data Fields de cada cliente NÃO
ficam mais fixos aqui no código -- eles são lidos da planilha `templates-por-cliente.xlsx`
(aba "Templates por Cliente"). Pra adicionar um cliente novo, basta preencher uma
linha nova na planilha -- não precisa mexer neste script.

ANTES DE RODAR
----------------
1. Instale as dependências:

   pip install openpyxl requests

2. Defina as variáveis de ambiente com suas credenciais (NUNCA cole direto no arquivo
   se ele for compartilhado ou for pro GitHub):

   export GEMINI_API_KEY="sua_chave_gemini"
   export CANVA_CLIENT_ID="seu_client_id"
   export CANVA_CLIENT_SECRET="seu_client_secret"

3. Você ainda precisa de um CANVA_ACCESS_TOKEN. Ele vem da troca do "code" que você
   recebeu ao autorizar a integração (redirect URL) por um token via OAuth.
   Isso é feito uma vez (o token pode ser renovado depois via refresh_token).
   Se ainda não tiver o access_token, veja a função `trocar_code_por_token()` abaixo
   -- rode ela uma vez, manualmente, passando o "code" que veio na URL de redirect.
   (Ou use o guia `setup_canva_oauth.sh` que caminha por esse processo passo a passo.)

4. Confira se PLANILHA_PATH abaixo aponta pro `templates-por-cliente.xlsx` certo,
   e se o cliente que você quer rodar já tem uma linha preenchida nela.
"""

import os
import sys
import time
import base64
import requests
import openpyxl

# ---------------------------------------------------------------------------
# CONFIGURAÇÃO
# ---------------------------------------------------------------------------
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")
CANVA_CLIENT_ID = os.environ.get("CANVA_CLIENT_ID", "")
CANVA_CLIENT_SECRET = os.environ.get("CANVA_CLIENT_SECRET", "")
CANVA_ACCESS_TOKEN = os.environ.get("CANVA_ACCESS_TOKEN", "")  # preenchido após o OAuth

# Caminho pra planilha de configuração por cliente (Brand Template ID + nomes dos
# Data Fields). Aponta pro arquivo local por padrão -- ajuste se ela for movida
# pra uma pasta compartilhada ou sincronizada.
PLANILHA_PATH = os.environ.get(
    "PLANILHA_CLIENTES_PATH",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates-por-cliente.xlsx"),
)
PLANILHA_ABA = "Templates por Cliente"

REDIRECT_URI = "http://127.0.0.1:3000/callback"

GEMINI_IMAGE_MODEL = "gemini-2.5-flash-image"  # "Nano Banana"
GEMINI_URL = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_IMAGE_MODEL}:generateContent"

CANVA_BASE = "https://api.canva.com/rest/v1"
CANVA_TOKEN_URL = "https://api.canva.com/rest/v1/oauth/token"


# ---------------------------------------------------------------------------
# PASSO ÚNICO (fazer uma vez): trocar o "code" da autorização por um access_token
# ---------------------------------------------------------------------------
def trocar_code_por_token(code: str) -> dict:
    """
    Rode isso uma única vez, manualmente, logo depois de autorizar a integração
    no navegador (você vai ver "?code=XXXX" na URL de redirect -- copie esse XXXX).
    Retorna um dict com 'access_token' e 'refresh_token'. Guarde os dois com segurança.
    """
    resp = requests.post(
        CANVA_TOKEN_URL,
        data={
            "grant_type": "authorization_code",
            "code": code,
            "redirect_uri": REDIRECT_URI,
            "client_id": CANVA_CLIENT_ID,
            "client_secret": CANVA_CLIENT_SECRET,
        },
        timeout=30,
    )
    resp.raise_for_status()
    return resp.json()


def renovar_token(refresh_token: str) -> dict:
    """Renova o access_token usando o refresh_token, sem precisar logar de novo."""
    resp = requests.post(
        CANVA_TOKEN_URL,
        data={
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
            "client_id": CANVA_CLIENT_ID,
            "client_secret": CANVA_CLIENT_SECRET,
        },
        timeout=30,
    )
    resp.raise_for_status()
    return resp.json()


# ---------------------------------------------------------------------------
# CONFIGURAÇÃO POR CLIENTE - lida da planilha `templates-por-cliente.xlsx`
# ---------------------------------------------------------------------------
def carregar_config_cliente(nome_cliente: str, planilha_path: str = PLANILHA_PATH) -> dict:
    """
    Abre a aba "Templates por Cliente" da planilha e retorna a configuração do
    cliente pedido: brand_template_id + os nomes exatos dos Data Fields no Canva.

    Colunas esperadas (na ordem): Cliente | Brand Template ID | Campo Imagem |
    Campo Título | Campo Tópico 1 | Campo Tópico 2 | Campo CTA | Link do Template
    """
    wb = openpyxl.load_workbook(planilha_path, read_only=True, data_only=True)
    if PLANILHA_ABA not in wb.sheetnames:
        raise ValueError(
            f"Aba '{PLANILHA_ABA}' não encontrada em {planilha_path}. "
            f"Abas disponíveis: {wb.sheetnames}"
        )
    aba = wb[PLANILHA_ABA]

    linhas = aba.iter_rows(values_only=True)
    cabecalho = next(linhas)
    colunas = {nome: idx for idx, nome in enumerate(cabecalho) if nome}

    obrigatorias = [
        "Cliente", "Brand Template ID", "Campo Imagem",
        "Campo Título", "Campo Tópico 1", "Campo Tópico 2", "Campo CTA",
    ]
    faltando = [c for c in obrigatorias if c not in colunas]
    if faltando:
        raise ValueError(f"Colunas faltando na planilha: {faltando}")

    for linha in linhas:
        if not linha or not linha[colunas["Cliente"]]:
            continue
        if str(linha[colunas["Cliente"]]).strip().lower() == nome_cliente.strip().lower():
            return {
                "brand_template_id": linha[colunas["Brand Template ID"]],
                "campo_imagem": linha[colunas["Campo Imagem"]],
                "campo_titulo": linha[colunas["Campo Título"]],
                "campo_topico_01": linha[colunas["Campo Tópico 1"]],
                "campo_topico_02": linha[colunas["Campo Tópico 2"]],
                "campo_cta": linha[colunas["Campo CTA"]],
            }

    raise ValueError(
        f"Cliente '{nome_cliente}' não encontrado na aba '{PLANILHA_ABA}' de {planilha_path}. "
        "Confira se o nome bate exatamente com a coluna 'Cliente' da planilha."
    )


# ---------------------------------------------------------------------------
# ETAPA 1 - Gerar a imagem "limpa" no Gemini
# ---------------------------------------------------------------------------
def gerar_imagem_gemini(prompt: str) -> bytes:
    headers = {
        "x-goog-api-key": GEMINI_API_KEY,
        "Content-Type": "application/json",
    }
    payload = {"contents": [{"parts": [{"text": prompt}]}]}

    resp = requests.post(GEMINI_URL, headers=headers, json=payload, timeout=120)
    resp.raise_for_status()
    data = resp.json()

    parts = data["candidates"][0]["content"]["parts"]
    image_part = next(p for p in parts if "inlineData" in p)
    return base64.b64decode(image_part["inlineData"]["data"])


# ---------------------------------------------------------------------------
# ETAPA 2 - Subir a imagem gerada como asset no Canva
# ---------------------------------------------------------------------------
def subir_asset_canva(image_bytes: bytes, nome_arquivo: str) -> str:
    headers = {
        "Authorization": f"Bearer {CANVA_ACCESS_TOKEN}",
        "Content-Type": "application/octet-stream",
        "Asset-Upload-Metadata": f'{{"name_base64": "{base64.b64encode(nome_arquivo.encode()).decode()}"}}',
    }
    resp = requests.post(f"{CANVA_BASE}/asset-uploads", headers=headers, data=image_bytes, timeout=60)
    resp.raise_for_status()
    job_id = resp.json()["job"]["id"]

    status_url = f"{CANVA_BASE}/asset-uploads/{job_id}"
    for _ in range(20):
        time.sleep(2)
        status = requests.get(status_url, headers={"Authorization": f"Bearer {CANVA_ACCESS_TOKEN}"}).json()
        if status["job"]["status"] == "success":
            return status["job"]["asset"]["id"]
        if status["job"]["status"] == "failed":
            raise RuntimeError(f"Upload falhou: {status}")
    raise TimeoutError("Upload do asset demorou demais")


# ---------------------------------------------------------------------------
# ETAPA 3 - Rodar o Autofill no Brand Template
# ---------------------------------------------------------------------------
def autofill_canva(
    config_cliente: dict,
    asset_id: str,
    titulo: str,
    topico_01: str,
    topico_02: str,
    cta: str,
) -> str:
    """
    `config_cliente` é o dict retornado por `carregar_config_cliente()` --
    ele traz o brand_template_id e os nomes exatos dos Data Fields desse
    cliente específico (podem variar de cliente pra cliente na planilha).
    """
    headers = {
        "Authorization": f"Bearer {CANVA_ACCESS_TOKEN}",
        "Content-Type": "application/json",
    }
    payload = {
        "brand_template_id": config_cliente["brand_template_id"],
        "data": {
            config_cliente["campo_imagem"]: {"type": "image", "asset_id": asset_id},
            config_cliente["campo_titulo"]: {"type": "text", "text": titulo},
            config_cliente["campo_topico_01"]: {"type": "text", "text": topico_01},
            config_cliente["campo_topico_02"]: {"type": "text", "text": topico_02},
            config_cliente["campo_cta"]: {"type": "text", "text": cta},
        },
    }
    resp = requests.post(f"{CANVA_BASE}/autofills", headers=headers, json=payload, timeout=60)
    resp.raise_for_status()
    job_id = resp.json()["job"]["id"]

    status_url = f"{CANVA_BASE}/autofills/{job_id}"
    for _ in range(20):
        time.sleep(2)
        status = requests.get(status_url, headers=headers).json()
        if status["job"]["status"] == "success":
            return status["job"]["result"]["design"]["url"]
        if status["job"]["status"] == "failed":
            raise RuntimeError(f"Autofill falhou: {status}")
    raise TimeoutError("Autofill demorou demais")


# ---------------------------------------------------------------------------
# EXEMPLO DE USO -- um criativo do conceito "inchaço" da Pod
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    # Se ainda não tem o CANVA_ACCESS_TOKEN, descomente as linhas abaixo,
    # rode uma vez com o "code" que veio na URL de redirect, e salve o
    # access_token e refresh_token retornados como variável de ambiente.
    #
    # tokens = trocar_code_por_token("COLE_O_CODE_AQUI")
    # print(tokens)  # copie 'access_token' pra CANVA_ACCESS_TOKEN
    # exit()

    # Nome do cliente a processar -- deve bater com a coluna "Cliente" na
    # planilha templates-por-cliente.xlsx. Pode ser passado por linha de
    # comando: `python pipeline_gemini_canva_final.py "Pod"`.
    CLIENTE = sys.argv[1] if len(sys.argv) > 1 else "Pod"

    print(f"Carregando configuração do cliente '{CLIENTE}' na planilha...")
    config_cliente = carregar_config_cliente(CLIENTE)

    prompt = (
        "Fotografia editorial de produto, Pod Super Shot em copo estilo shot, "
        "fundo neutro, luz suave lateral, sem texto, sem grão excessivo"
    )

    print("Gerando imagem no Gemini...")
    imagem = gerar_imagem_gemini(prompt)

    print("Subindo imagem pro Canva...")
    asset_id = subir_asset_canva(imagem, "pod_teste_v1.png")

    print("Aplicando template (Autofill)...")
    link_final = autofill_canva(
        config_cliente=config_cliente,
        asset_id=asset_id,
        titulo="Super shot que desincha",
        topico_01="Ação termogênica",
        topico_02="Ajuda na digestão",
        cta="Experimente já",
    )

    print("Criativo pronto:", link_final)
