from flask import Flask, jsonify, request, redirect, url_for
from datetime import datetime
import base64
import json
import os
import secrets
from urllib.parse import urlencode

import pandas as pd
import requests
from dotenv import load_dotenv
from requests_toolbelt.multipart.encoder import MultipartEncoder  # Para fazer upload do drive

# Carrega as variáveis de ambiente
load_dotenv()

# Inicialização da aplicação flask
app = Flask(__name__)

# ------------ VARIÁVEIS DE CONFIGURAÇÃO --------------------

# Conta Azul
CLIENT_ID = os.getenv("CONTA_AZUL_CLIENT_ID")
CLIENT_SECRET = os.getenv("CONTA_AZUL_CLIENT_SECRET")
REDIRECT_URI = os.getenv("CONTA_AZUL_REDIRECT_URI") # Deve ser http://127.0.0.1:5000/callback
# Endpoints OAuth 2.0 - Sandbox (modo desenvolvimento/teste)
# Para produção, use: https://auth.contaazul.com/oauth2/authorize
AUTH_URL = "https://auth.contaazul.com/oauth2/authorize"
TOKEN_URL = "https://auth.contaazul.com/oauth2/token"
BASE_API_URL = "https://api-v2.contaazul.com/v1"

# Variável global para o token de acesso. 
ACCESS_TOKEN = None # Token de acesso da Conta Azul (curto prazo).
REFRESH_TOKEN = None # Token de renovação da Conta Azul (longo prazo).
OAUTH_STATE = None # Estado CSRF para proteção OAuth 2.0

# Google Drive
GOOGLE_CLIENT_ID = os.getenv("GOOGLE_CLIENT_ID")
GOOGLE_CLIENT_SECRET = os.getenv("GOOGLE_CLIENT_SECRET")
GOOGLE_REDIRECT_URI = os.getenv("GOOGLE_REDIRECT_URI") # Deve ser http://127.0.0.1:5000/google_callback
GOOGLE_DRIVE_TOKEN = None # Token do Google Drive
GOOGLE_DRIVE_UPLOAD_URL = "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart"
GOOGLE_AUTH_URL = "https://accounts.google.com/o/oauth2/auth"
GOOGLE_TOKEN_URL = "https://oauth2.googleapis.com/token"

# ------------- FUNÇÕES DE ORQUESTRAÇÃO --------------------------

def refresh_conta_azul(refresh_token):
    """
        Usa o refresh token para obter um novo token de acesso na Conta Azul. 
        Retorna o novo token de acesso e o novo refresh token (se possível).
    """
    global ACCESS_TOKEN, REFRESH_TOKEN
    
    if not refresh_token:
        raise Exception("Refresh Token não disponível.")

    # Monta o header Authorization: Basic base64(CLIENT_ID:CLIENT_SECRET)
    basic_token = base64.b64encode(f"{CLIENT_ID}:{CLIENT_SECRET}".encode()).decode()
    headers = {
        "Authorization": f"Basic {basic_token}",
        "Content-Type": "application/x-www-form-urlencoded",
    }

    token_payload = {
        "grant_type": "refresh_token",
        "refresh_token": refresh_token,
    }

    try:
        response = requests.post(TOKEN_URL, data=token_payload, headers=headers)
        response.raise_for_status()
        token_data = response.json()
        
        # ATUALIZAÇÃO GLOBAL: Armazena o novo access token
        ACCESS_TOKEN = token_data.get('access_token')
        
        # O refresh_token pode ser rotativo, então o atualizamos se vier na resposta
        novo_refresh_token = token_data.get('refresh_token')
        if novo_refresh_token:
            REFRESH_TOKEN = novo_refresh_token
        
        print("[SUCESSO] Token da Conta Azul renovado!")
        return ACCESS_TOKEN
        
    except requests.exceptions.RequestException as e:
        print(f"[ERRO REFRESH] Falha ao renovar Token: {e}")
        raise Exception("Falha ao renovar o Access Token da Conta Azul.")
    
    

def obter_dados_conta_azul(tipo_relatorio, token):
    # Faz a requisição GET para a API da Conta Azul para obter dados financeiros.

    endpoints = {
        'contas_a_pagar': f'{BASE_API_URL}/financeiro/eventos-financeiros/contas-a-pagar/buscar',
        'contas_a_receber': f'{BASE_API_URL}/financeiro/eventos-financeiros/contas-a-receber/buscar'
    }

    endpoint = endpoints.get(tipo_relatorio)

    if not endpoint:
        raise ValueError(f"Endpoint não mapeado para o tipo: {tipo_relatorio}")
    
    # Configura os headers com o token de acesso.
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }

    print(f"[INFO] Buscando dados em: {endpoint}")
    try:
        response = requests.get(endpoint, headers=headers)
        response.raise_for_status()

        return response.json()
    
    except requests.exceptions.HTTPError as http_err:
        print(f"[ERRO HTTP] {http_err} - Resposta: {response.text}")
        raise Exception(f"Falha no API da Conta Azul. Status: {response.status_code}")
    except requests.exceptions.RequestException as req_err:
        print(f"[ERRO REQ] Falha na conexão: {req_err}")
        raise Exception("Falha ao conectar com a API da Conta Azul.")



def generate_excel(dados_json, tipo_relatorio):
    # Converte o JSON em um DataFrame e o salva como .xlsx

    # Tentativa de extrair a lista de itens, se o JSON for um objeto encapsulado
    dados_para_df = (
        dados_json.get("items")
        if isinstance(dados_json, dict) and "items" in dados_json
        else dados_json
    )

    # Esperamos uma lista de itens para montar o DataFrame
    if not isinstance(dados_para_df, list):
        print(
            "[ALERTA] Dados JSON não estão no formato de lista esperado. Criando DF vazio."
        )
        dados_para_df = []
    
    # Criação do DataFrame
    df = pd.DataFrame(dados_para_df)

    # Gerando nome do arquivo
    nome_arquivo = f"{tipo_relatorio}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    # Salva em um diretório temporário
    caminho_arquivo = os.path.join("temp_files", nome_arquivo)

    os.makedirs(os.path.dirname(caminho_arquivo), exist_ok=True)

    # Exporta para Excel
    try:
        df.to_excel(caminho_arquivo, index=False, engine='openpyxl')
        print(f"[SUCESSO] Arquivo excel gerado em: {caminho_arquivo}")
        return caminho_arquivo
    except Exception as e:
        print(f"[ERRO] Falha ao gerar arquivo excel: {e}")
        raise Exception("Falha na geração de arquivo excel")    



def upload_to_drive(caminho, nome, token_google):
    # Faz o upload do arquivo e remove o arquivo localmente. 

    if not token_google:
        raise Exception(
            "Token do Google Drive não encontrado. Autentique primeiro em /google_auth."
        )

    file_id = None
    url_final = 'ERRO_NAO_PROCESSADO'

    # Metadados do Google Drive
    metadata = {
        "name": nome,
        "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        # 'parents': ['ID_DA_PASTA']
    }

    # Upload Multipart/Related
    try:
        print(f'[INFO] Iniciando upload do arquivo para o Google Drive: {nome}')

        # Encoder para a requisição Multipart com os metadados e o conteúdo
        encoder = MultipartEncoder(
            fields={
                "metadata": ("metadata", json.dumps(metadata), "application/json"),
                "file": (
                    nome,
                    open(caminho, "rb"),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                ),
            }
        )

        headers_upload = {
            "Authorization": f"Bearer {token_google}",
            "Content-Type": encoder.content_type,
        }

        # Faz o POST para o endpoint de upload
        response = requests.post(
            GOOGLE_DRIVE_UPLOAD_URL,
            data=encoder,
            headers=headers_upload
        )
        response.raise_for_status()

        response_json = response.json()
        file_id = response_json.get('id')

        if file_id:
            url_final = f"https://drive.google.com/file/d/{file_id}/view?usp=drivesdk"
            print(f"[SUCESSO] Upload para o Google Drive concluído. File ID: {file_id}")
    except requests.exceptions.RequestException as e:
        print(f"[ERRO G-DRIVE] Falha no upload para o Google Drive: {e}")
        raise Exception(f"Falha no upload para o Google Drive. Verifique o token e as permissões.")
    
    finally:
        # Limpeza do arquivo temporário. 
        try:
            os.remove(caminho)
            print(f"[INFO] Arquivo temporário '{nome}' removido com sucesso.")
        except Exception as e:
            print(f"[ALERTA] Não foi possível remover o arquivo temporário: {e}")
    
    return url_final



@app.route('/auth')
def auth():
    state = secrets.token_urlsafe(16)
    params = {
        "response_type": "code",
        "client_id": CLIENT_ID,
        "redirect_uri": REDIRECT_URI,       
        "state": state,
        "scope": "openid profile aws.cognito.signin.user.admin"
    }
    url = AUTH_URL + "?" + requests.compat.urlencode(params)
    return redirect(url)

@app.route('/callback')
def callback():
    global ACCESS_TOKEN, REFRESH_TOKEN  # <– IMPORTANTE

    code = request.args.get("code")
    state = request.args.get("state")

    if not code:
        return "Erro: código não recebido", 400

    # troca código por token
    basic = base64.b64encode(f"{CLIENT_ID}:{CLIENT_SECRET}".encode()).decode()
    headers = {
        "Authorization": f"Basic {basic}",
        "Content-Type": "application/x-www-form-urlencoded"
    }
    data = {
        "grant_type": "authorization_code",
        "code": code,
        "redirect_uri": REDIRECT_URI
    }

    resp = requests.post(TOKEN_URL, data=data, headers=headers)
    if resp.status_code != 200:
        return f"Falha ao trocar code por token: {resp.status_code} — {resp.text}", 500

    token_data = resp.json()

    # ⚠️ AQUI é onde estava faltando
    ACCESS_TOKEN = token_data.get("access_token")
    REFRESH_TOKEN = token_data.get("refresh_token")

    print("[SUCESSO] Tokens da Conta Azul armazenados em memória.")
    print("ACCESS_TOKEN presente?", bool(ACCESS_TOKEN))
    print("REFRESH_TOKEN presente?", bool(REFRESH_TOKEN))

    # Não é legal devolver o token inteiro em produção, mas pra dev isso ajuda
    return jsonify({
        "status": "Autenticação concluída e tokens armazenados em memória.",
        "access_token_presente": bool(ACCESS_TOKEN),
        "refresh_token_presente": bool(REFRESH_TOKEN),
        "proximo_passo": "Agora você pode chamar /gerar_relatorio"
    })

@app.route('/refresh_ca_token', methods=['POST'])
def refresh_token_ca():
    global ACCESS_TOKEN, REFRESH_TOKEN

    if not REFRESH_TOKEN:
        return jsonify({"erro": "Refresh Token não disponível. Faça o login via /auth primeiro."}), 401
    
    try:
        refresh_conta_azul(REFRESH_TOKEN)
        return jsonify({
            "status": "Renovação de Token da Conta Azul bem-sucedida.",
            "access_token_presente": bool(ACCESS_TOKEN),
            "refresh_token_presente": bool(REFRESH_TOKEN)
        }), 200
    except Exception as e:
        return jsonify({"erro": "Falha na renovação do token.", "detalhe": str(e)}), 500

# ----------------------- ROTAS DE AUTENTICAÇÃO OAUTH 2.0 (GOOGLE DRIVE) ---------------------------------------

@app.route('/google_auth', methods=['GET'])
def google_authenticate():
    global GOOGLE_DRIVE_TOKEN
    GOOGLE_DRIVE_TOKEN = None

    GOOGLE_SCOPE = "https://www.googleapis.com/auth/drive.file"

    if not GOOGLE_CLIENT_ID or not GOOGLE_REDIRECT_URI:
        return jsonify({"erro": "Credenciais Google Drive não configuradas."}), 500

    auth_params = {
        "client_id": GOOGLE_CLIENT_ID,
        "redirect_uri": GOOGLE_REDIRECT_URI,
        "response_type": "code",
        "scope": GOOGLE_SCOPE,
        "access_type": "offline",
        "prompt": "consent"
    }

    auth_redirect = f"{GOOGLE_AUTH_URL}?{'&'.join([f'{k}={v}' for k, v in auth_params.items()])}"
    print(f"\n[INFO] Iniciando autenticação Google Drive.")
    return redirect(auth_redirect)

@app.route('/google_callback', methods=['GET'])
def google_callback():
    # Recebe o código de autorização do Google e o troca pelo Token de Acesso do Drive.
    global GOOGLE_DRIVE_TOKEN

    auth_code = request.args.get('code')
    if not auth_code:
        return jsonify({"erro": "Autenticação Google falhou: Código não recebido"}), 400
    
    token_payload = {
        "grant_type": "authorization_code",
        "code": auth_code,
        "redirect_uri": GOOGLE_REDIRECT_URI,
        "client_id": GOOGLE_CLIENT_ID,
        "client_secret": GOOGLE_CLIENT_SECRET
    }

    response = requests.post(GOOGLE_TOKEN_URL, data=token_payload)
    response.raise_for_status()
    token_data = response.json()

    GOOGLE_DRIVE_TOKEN = token_data.get('access_token')

    return jsonify({
        "status": "Autenticação Google Drive Concluída",
        "google_drive_token_presente": bool(GOOGLE_DRIVE_TOKEN),
        "proximo_passo": "Ambos os tokens estão OK. Use a rota POST /gerar_relatorio para gerar e salvar o Excel."
    })

# ------------------ ROTAS DA API -------------------------------------

@app.route('/', methods=['GET'])
def home():
    # Confirma que o webservice está rodando.
    return jsonify({
        "status": "Servidor REST Conta Azul rodando com sucesso!", 
        "framework": "Flask",
        "token_disponivel": bool(ACCESS_TOKEN),
        "instrucao": "Use a rota POST /gerar_relatorio para iniciar o processo."
    })

@app.route('/gerar_relatorio', methods=['GET', 'POST'])
def gerar_relatorio():
    global ACCESS_TOKEN, REFRESH_TOKEN, GOOGLE_DRIVE_TOKEN

    print(f"ACCESS_TOKEN: {ACCESS_TOKEN}")
    print(f"REFRESH_TOKEN: {REFRESH_TOKEN}")

    if not ACCESS_TOKEN or not REFRESH_TOKEN:
        return jsonify({
            "erro": "Tokens da Conta Azul não encontrados.",
            "detalhe": "Autentique primeiro na rota /auth para obter access_token e refresh_token."
        }), 401

    # 1) Tentar pegar tipo_relatorio dependendo do método
    tipo_relatorio = None

    if request.method == 'POST':
        data = request.get_json(silent=True) or {}
        tipo_relatorio = (data.get('tipo_relatorio') or '').lower()
    else:  # GET
        tipo_relatorio = (request.args.get('tipo_relatorio') or '').lower()

    if not tipo_relatorio:
        return jsonify({
            "erro": "É necessário informar 'tipo_relatorio'.",
            "exemplos": {
                "GET": "/gerar_relatorio?tipo_relatorio=contas_a_pagar",
                "POST_JSON": {"tipo_relatorio": "contas_a_pagar"}
            }
        }), 400

    if tipo_relatorio not in ['contas_a_pagar', 'contas_a_receber']:
        return jsonify({
            "erro": "Tipo de relatório inválido. Escolha 'contas_a_pagar' ou 'contas_a_receber'."
        }), 400

    print(f"\n[INFO] Pedido recebido: Gerar relatório de {tipo_relatorio}")

    try:
        # 3. BUSCAR DADOS NA CONTA AZUL (1ª tentativa)
        try:
            dados_api = obter_dados_conta_azul(tipo_relatorio, ACCESS_TOKEN)

        except Exception as e_primeira:
            print(f"[ALERTA] Falha na 1ª tentativa com access_token atual: {e_primeira}")
            print("[INFO] Tentando renovar o token da Conta Azul com o refresh_token...")

            try:
                novo_token = refresh_conta_azul(REFRESH_TOKEN)
                ACCESS_TOKEN = novo_token
                dados_api = obter_dados_conta_azul(tipo_relatorio, ACCESS_TOKEN)
                print("[SUCESSO] Requisição bem-sucedida após renovação do token.")
            except Exception as e_segunda:
                print(f"[ERRO] Falha ao renovar token ou refazer requisição: {e_segunda}")
                return jsonify({
                    "erro": "Falha ao buscar dados na Conta Azul mesmo após tentar renovar o token.",
                    "detalhe": str(e_segunda)
                }), 500

        # 4. TRATAMENTO E GERAÇÃO DO EXCEL
        caminho_do_excel = generate_excel(dados_api, tipo_relatorio)
        nome_arquivo = os.path.basename(caminho_do_excel)

        # 5. SALVA NA NUVEM (ou comenta se ainda não estiver usando)
        url_drive = upload_to_drive(caminho_do_excel, nome_arquivo, GOOGLE_DRIVE_TOKEN)

        total_registros = len(
            dados_api.get('items', []) if isinstance(dados_api, dict) else dados_api
        )

        return jsonify({
            "status": "Relatório processado e salvo no Google Drive",
            "tipo_solicitado": tipo_relatorio,
            "total_registros_processados": total_registros,
            "link_relatorio_final": url_drive
        }), 200

    except Exception as e:
        print(f"[ERRO FATAL] {e}")
        return jsonify({
            "erro": "Erro fatal ao processar a requisição",
            "detalhe": str(e)
        }), 500


# ------------------- INICIALIZAÇÃO DO SERVIDOR -------------------------------

if __name__ == '__main__':

    if not os.path.exists("temp_files"):
        os.makedirs('temp_files')

    print(f"\n Servidor Flask iniciado. Acesse: http://127.0.0.1:5000/")
    app.run(debug=True, host='0.0.0.0', port=5000)