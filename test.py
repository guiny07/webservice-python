# app_min_conta_azul.py
from flask import Flask, redirect, request, jsonify
import os, secrets, base64
import requests

app = Flask(__name__)

CLIENT_ID = os.getenv("CONTA_AZUL_CLIENT_ID")
CLIENT_SECRET = os.getenv("CONTA_AZUL_CLIENT_SECRET")
REDIRECT_URI = os.getenv("CONTA_AZUL_REDIRECT_URI")  # ex: http://127.0.0.1:5000/callback

AUTH_URL = "https://auth.contaazul.com/oauth2/authorize"
TOKEN_URL = "https://auth.contaazul.com/oauth2/token"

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
    code = request.args.get("code")
    state = request.args.get("state")
    if not code:
        return "Erro: código não recebido", 400

    # troca código por token
    basic = base64.b64encode(f"{CLIENT_ID}:{CLIENT_SECRET}".encode()).decode()
    headers = {"Authorization": f"Basic {basic}", "Content-Type": "application/x-www-form-urlencoded"}
    data = {
        "grant_type": "authorization_code",
        "code": code,
        "redirect_uri": REDIRECT_URI
    }
    resp = requests.post(TOKEN_URL, data=data, headers=headers)
    if resp.status_code != 200:
        return f"Falha ao trocar code por token: {resp.status_code} — {resp.text}", 500
    return jsonify(resp.json())

if __name__ == '__main__':
    app.run(debug=True, port=5000)
