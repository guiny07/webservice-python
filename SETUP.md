# Guia de Instalação e Configuração

## 1. Criar Ambiente Virtual (venv)

No terminal WSL, dentro da pasta do projeto:

```bash
python3 -m venv venv
```

## 2. Ativar o Ambiente Virtual

```bash
source venv/bin/activate
```

Você verá `(venv)` no início da linha do terminal quando estiver ativo.

## 3. Instalar Dependências

Com o venv ativado:

```bash
pip install -r requirements.txt
```

Ou instale manualmente:

```bash
pip install flask requests python-dotenv pandas openpyxl requests-toolbelt
```

## 4. Criar Arquivo .env

Crie um arquivo `.env` na raiz do projeto com o seguinte conteúdo:

```env
# ----------------- Conta Azul (Sandbox) -----------------
CONTA_AZUL_CLIENT_ID=seu_client_id_aqui
CONTA_AZUL_CLIENT_SECRET=seu_client_secret_aqui
CONTA_AZUL_REDIRECT_URI=http://127.0.0.1:5000/callback

# ----------------- Google Drive -----------------
GOOGLE_CLIENT_ID=seu_google_client_id_aqui
GOOGLE_CLIENT_SECRET=seu_google_client_secret_aqui
GOOGLE_REDIRECT_URI=http://127.0.0.1:5000/google_callback
```

**IMPORTANTE:** Substitua os valores pelos seus credenciais reais:
- **Conta Azul:** Obtenha em https://developers.contaazul.com/ (modo Sandbox)
- **Google Drive:** Obtenha em https://console.cloud.google.com/ (criar projeto OAuth 2.0)

## 5. Executar o Servidor

Com o venv ativado:

```bash
python app.py
```

O servidor iniciará em: `http://127.0.0.1:5000/`

## 6. Desativar o Ambiente Virtual (quando terminar)

```bash
deactivate
```

---

## Comandos Rápidos (Resumo)

```bash
# Criar venv
python3 -m venv venv

# Ativar venv
source venv/bin/activate

# Instalar dependências
pip install -r requirements.txt

# Executar servidor
python app.py
```

