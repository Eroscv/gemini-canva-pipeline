# Pipeline Gemini → Canva Autofill

Automação que gera a imagem de um criativo no **Gemini** (modelo `gemini-2.5-flash-image`,
apelidado "Nano Banana"), sobe essa imagem como asset no **Canva** e aplica o design
final num **Brand Template** via **Canva Autofill API** — texto, tópicos e CTA incluídos.

Suporta múltiplos clientes: cada cliente tem sua própria linha na planilha
`templates-por-cliente.xlsx`, com o Brand Template ID e os nomes exatos dos Data Fields
daquele template. O script lê essa planilha em tempo de execução — não precisa editar
código pra adicionar um cliente novo.

## Arquivos

| Arquivo | O que é |
|---|---|
| [`pipeline_gemini_canva_final.py`](pipeline_gemini_canva_final.py) | Script principal: Gemini → upload de asset → Autofill no Canva |
| [`templates-por-cliente.xlsx`](templates-por-cliente.xlsx) | Planilha de configuração — uma linha por cliente/Brand Template |
| [`setup_canva_oauth.sh`](setup_canva_oauth.sh) | Wizard interativo pra obter as credenciais OAuth do Canva |

## Pré-requisitos

- Python 3.8+
- Uma conta Canva com plano que suporte **Brand Templates** e **Autofill API** (Enterprise)
- Uma chave de API do **Gemini** ([Google AI Studio](https://aistudio.google.com/apikey))
- Uma integração criada no [Canva Developer Portal](https://www.canva.com/developers/)

```bash
pip install requests openpyxl
```

## 1. Configurar o Brand Template no Canva

1. Monte o design no Canva com os elementos que vão ser preenchidos automaticamente
   (foto do produto, título, tópicos, CTA).
2. Marque cada elemento como **Data Field** (dê um nome pra cada um).
3. Publique o Brand Template e copie o ID dele — aparece na URL:
   `canva.com/brand/brand-templates/SEU_ID_AQUI`.

## 2. Preencher a planilha `templates-por-cliente.xlsx`

Aba **"Templates por Cliente"** — uma linha por cliente:

| Cliente | Brand Template ID | Campo Imagem | Campo Título | Campo Tópico 1 | Campo Tópico 2 | Campo CTA | Link do Template |
|---|---|---|---|---|---|---|---|
| Pod | EAHTg0sLA-0 | foto_produto | Título | Tópico 01 | Tópico 02 | CTA | https://www.canva.com/brand/brand-templates/EAHTg0sLA-0 |

Os nomes nas colunas "Campo ..." precisam bater **exatamente** com os nomes que você deu
aos Data Fields no Canva (maiúsculas/minúsculas e acentos importam). A aba "Como usar" da
planilha traz o mesmo passo a passo.

## 3. Obter as credenciais do Canva (OAuth)

Rode o wizard — ele te guia pelos passos que só quem está logado na conta Canva pode fazer
(criar a integração, gerar Client ID/Secret, autorizar e capturar o `access_token`):

```bash
./setup_canva_oauth.sh
```

Ao final, ele salva `CANVA_CLIENT_ID`, `CANVA_CLIENT_SECRET`, `CANVA_ACCESS_TOKEN` e
`CANVA_REFRESH_TOKEN` num arquivo `.env.canva` local (esse arquivo **nunca** é commitado —
está no `.gitignore`).

> O `access_token` expira. Use `renovar_token()` (já no script) com o `refresh_token`
> salvo pra gerar um novo, sem repetir a autorização no navegador.

## 4. Rodar o pipeline

```bash
export $(grep -v '^#' .env.canva | xargs)
export GEMINI_API_KEY="sua_chave_gemini"

python3 pipeline_gemini_canva_final.py "Pod"
```

O argumento (`"Pod"`) é o nome do cliente — precisa bater com a coluna "Cliente" da
planilha. Se omitido, o script usa `"Pod"` como padrão.

O script imprime o progresso e, no final, o link do design pronto no Canva.

## Antes de testar via API: validação manual (recomendado)

Antes de investir tempo configurando a integração OAuth, vale validar se o resultado do
Autofill fica bom testando manualmente pela interface do Canva:

1. No Brand Template, vá em **Apps → Data autofill → Custom**.
2. Conecte a uma fonte de dados simples (pode ser esta própria planilha, ou uma aba/CSV
   com uma linha por criativo: imagem + título + tópicos + CTA).
3. Gere 1-2 designs de teste e confira o resultado visual antes de automatizar.

## Segurança

- Nunca cole `CANVA_CLIENT_SECRET`, `CANVA_ACCESS_TOKEN` ou `GEMINI_API_KEY` direto no
  código — sempre via variável de ambiente.
- `.env`, `.env.*` e `.env.canva` estão no `.gitignore` — não commite essas credenciais.
- O `CANVA_REFRESH_TOKEN` também é sensível: quem tiver esse valor consegue gerar novos
  `access_token` sem precisar logar de novo.
