from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
import io
import os
import time
import re
import shutil
import tempfile
import zipfile
import requests
from openpyxl import load_workbook
from dotenv import load_dotenv

load_dotenv()  # Carrega as variáveis do arquivo .env localmente

app = Flask(__name__)
CORS(
    app,
    expose_headers=[
        "Content-Disposition",
        "X-CNPJ-Status",
        "X-Parcial",
    ],
)

# ================= CONFIGURAÇÕES =================
API_KEY = (os.environ.get("API_KEY") or "").strip()
ARQUIVO_MODELO = "SUPERMERCADO PONTO CERTO_CADASTRO (1).xlsx"

# Opcional no Render: ex. "45d" (padrão da API), "7d", "1d" ou "5m"
CNPJA_CERT_MAX_AGE = (os.environ.get("CNPJA_CERT_MAX_AGE") or "").strip()
# =================================================

os.makedirs("./temp", exist_ok=True)


# ---------- BLOCO ORIGINAL DA PLANILHA (NÃO ALTERADO) ----------
def consultar_cnpj(cnpj):
    url = f"https://api.cnpja.com/office/{cnpj}?registrations=PR"
    headers = {"Authorization": API_KEY}
    try:
        response = requests.get(url, headers=headers, timeout=25)
        if response.status_code == 200:
            return response.json(), None
        elif response.status_code in [401, 402, 403, 429]:
            return None, "creditos"
        else:
            print(f"Erro na API. Código: {response.status_code}")
            return None, "servidor"
    except Exception as e:
        print(f"Erro na conexão com API: {e}")
        return None, "servidor"

def formatar_cnpj(cnpj_string):
    cnpj = re.sub(r'\D', '', str(cnpj_string)).zfill(14)
    return f"{cnpj[:2]}.{cnpj[2:5]}.{cnpj[5:8]}/{cnpj[8:12]}-{cnpj[12:]}"

def formatar_cep(cep_string):
    cep = re.sub(r'\D', '', str(cep_string)).zfill(8)
    return f"{cep[:2]}.{cep[2:5]}-{cep[5:]}"

def formatar_data(data_string):
    if not data_string: return ""
    partes = str(data_string).split('-')
    if len(partes) == 3: return f"{partes[2]}/{partes[1]}/{partes[0]}"
    return data_string

def gerar_excel(cnpj_limpo, pasta_destino, nome_rep="", codigo_rep=""):
    dados, erro_api = consultar_cnpj(cnpj_limpo)

    if erro_api:
        return None, erro_api

    empresa = dados.get('company', {})
    razao_social = empresa.get('name', '')
    nome_fantasia = dados.get('alias') or razao_social
    data_fundacao = formatar_data(dados.get('founded', ''))

    inscricoes = dados.get('registrations', [])
    inscricao_estadual = ""
    for ie in inscricoes:
        if ie.get('state') == 'PR' and ie.get('enabled'):
            inscricao_estadual = ie.get('number', '')
            break

    endereco = dados.get('address', {})
    rua = endereco.get('street', '')
    numero = endereco.get('number', '')
    bairro = endereco.get('district', '')
    cep = formatar_cep(endereco.get('zip', ''))
    cidade = endereco.get('city', '')
    estado = endereco.get('state', '')
    endereco_completo = f"{rua}, {numero}"

    emails = dados.get('emails', [])
    email = emails[0].get('address', '') if emails else ''

    telefones = dados.get('phones', [])
    telefone = f"({telefones[0].get('area')}) {telefones[0].get('number')}" if telefones else ''

    membros = empresa.get('members', [])

    try:
        wb = load_workbook(ARQUIVO_MODELO)
        ws = wb.active

        celulas_limpar = ['H7', 'M8', 'H8', 'H9', 'M9', 'H10', 'M10', 'H11', 'M11', 'P11', 'H12', 'H13', 'M13', 'H15', 'M15']
        for celula in celulas_limpar:
            ws[celula] = None

        for row in range(20, 25):
            ws[f'C{row}'] = None
            ws[f'J{row}'] = None

        ws['H7'] = razao_social
        ws['M8'] = data_fundacao
        ws['H8'] = nome_fantasia
        ws['H9'] = formatar_cnpj(cnpj_limpo)
        ws['M9'] = inscricao_estadual
        ws['H10'] = endereco_completo
        ws['M10'] = cep
        ws['H11'] = bairro
        ws['M11'] = cidade
        ws['P11'] = estado
        ws['H12'] = telefone
        ws['H13'] = email
        ws['M13'] = email

        if nome_rep:
            ws['H15'] = nome_rep
        if codigo_rep:
            ws['M15'] = codigo_rep

        linha_socio = 20
        for socio in membros[:5]:
            pessoa = socio.get('person', {})
            ws[f'C{linha_socio}'] = pessoa.get('name', '')
            ws[f'J{linha_socio}'] = pessoa.get('taxId', '')
            linha_socio += 1

        nome_arquivo_seguro = re.sub(r'[\\/*?:"<>|]', "", str(nome_fantasia)).strip()
        if not nome_arquivo_seguro:
            nome_arquivo_seguro = f"Sem_Nome_{cnpj_limpo}"

        caminho_salvamento = os.path.join(pasta_destino, f"{nome_arquivo_seguro}_cadastro.xlsx")
        wb.save(caminho_salvamento)

        return caminho_salvamento, None
    except Exception as e:
        print(f"Erro ao manipular o Excel: {e}")
        return None, "servidor"
# -----------------------------------------------------------------


# ---------- EMISSÃO DO CARTÃO CNPJ EM PDF (API v2) ----------
def baixar_cartao_cnpj(cnpj_limpo):
    """
    Chama GET /v2/establishments/{taxId}/dossier?certificates=RFB_REGISTRATION.
    Retorna (pdf_bytes | None, status, detalhe_log).
    """
    if not API_KEY:
        return None, "autorizacao", "API_KEY não configurada."

    url = f"https://api.cnpja.com/v2/establishments/{cnpj_limpo}/dossier"
    headers = {"Authorization": API_KEY, "Accept": "application/pdf"}
    params = {"certificates": "RFB_REGISTRATION"}
    if CNPJA_CERT_MAX_AGE:
        params["maxAge"] = CNPJA_CERT_MAX_AGE

    try:
        response = requests.get(url, headers=headers, params=params, timeout=65)
        content_type = response.headers.get("Content-Type", "").lower()

        if response.status_code == 200 and "pdf" in content_type:
            return response.content, "ok", None

        if response.status_code == 206 and "pdf" in content_type:
            return response.content, "parcial", "Retorno 206 (parcial/cache)."

        erro_json = {}
        try:
            parsed = response.json()
            if isinstance(parsed, dict):
                erro_json = parsed
        except ValueError:
            pass
        codigo_erro = erro_json.get("code", "")

        if response.status_code == 404:
            print(f"[DOSSIER 404] {cnpj_limpo} RFB_REGISTRATION: {codigo_erro}")
            return None, "sem_registro", codigo_erro or "ESTABLISHMENT_DOSSIER_EMPTY"

        if response.status_code == 402:
            print(f"[DOSSIER 402] {cnpj_limpo} RFB_REGISTRATION: {codigo_erro}")
            return None, "creditos", codigo_erro or "QUOTA_EXCEEDED"

        if response.status_code in (401, 403):
            detalhe = codigo_erro or erro_json.get("message", "") or response.text[:200]
            print(f"[DOSSIER {response.status_code}] {cnpj_limpo} RFB_REGISTRATION: {detalhe}")
            return None, "autorizacao", f"HTTP {response.status_code}: {detalhe}"

        if response.status_code == 504:
            print(f"[DOSSIER 504] {cnpj_limpo} RFB_REGISTRATION: timeout na API")
            return None, "timeout", "REQUEST_TIMED_OUT"

        print(f"[DOSSIER {response.status_code}] {cnpj_limpo} RFB_REGISTRATION: {response.text[:200]}")
        return None, "erro", f"HTTP_{response.status_code}"

    except requests.RequestException as e:
        print(f"[DOSSIER EXC] {cnpj_limpo} RFB_REGISTRATION: {e}")
        return None, "erro", str(e)


def montar_pacote_cliente(zf, pasta_prefixo, cnpj_limpo, caminho_excel):
    """Adiciona a planilha original + Cartão CNPJ PDF ao ZIP."""
    nome_excel = os.path.basename(caminho_excel)
    nome_seguro = nome_excel.removesuffix("_cadastro.xlsx")
    base = f"{pasta_prefixo}/" if pasta_prefixo else ""

    zf.write(caminho_excel, arcname=f"{base}{nome_excel}")

    pdf_cnpj, status_cnpj, msg_cnpj = baixar_cartao_cnpj(cnpj_limpo)

    if status_cnpj == "creditos":
        return {"erro": "creditos"}
    if status_cnpj == "autorizacao":
        return {"erro": "autorizacao", "detalhe": msg_cnpj}

    if pdf_cnpj:
        zf.writestr(f"{base}{nome_seguro}_cartao_cnpj.pdf", pdf_cnpj)

    return {
        "erro": None,
        "nome_seguro": nome_seguro,
        "cnpj_ok": pdf_cnpj is not None,
        "parcial": status_cnpj == "parcial",
    }
# -----------------------------------------------------------------


@app.route('/gerar_unico', methods=['POST'])
def rota_unico():
    dados = request.get_json(silent=True) or {}
    cnpj_limpo = re.sub(r'\D', '', str(dados.get('cnpj') or ''))
    nome_rep = dados.get('nome_representante', '')
    codigo_rep = dados.get('codigo_representante', '')

    if len(cnpj_limpo) != 14:
        return jsonify({"erro": "cnpj_invalido", "mensagem": "CNPJ inválido."}), 400

    pasta_temp = tempfile.mkdtemp(dir="./temp")
    try:
        caminho_arquivo, erro = gerar_excel(cnpj_limpo, pasta_temp, nome_rep, codigo_rep)
        if erro == "creditos":
            return jsonify({"erro": "creditos"}), 400
        elif erro == "servidor" or not caminho_arquivo:
            return jsonify({"erro": "servidor"}), 500

        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            resultado = montar_pacote_cliente(zf, "", cnpj_limpo, caminho_arquivo)

        if resultado.get("erro") == "creditos":
            return jsonify({"erro": "creditos"}), 400
        if resultado.get("erro") == "autorizacao":
            return jsonify({
                "erro": "autorizacao",
                "mensagem": resultado.get("detalhe") or "Chave de API sem permissão na API v2."
            }), 403

        zip_buffer.seek(0)
        response = send_file(
            zip_buffer,
            mimetype="application/zip",
            as_attachment=True,
            download_name=f"{resultado['nome_seguro']}_{cnpj_limpo}.zip",
        )
        response.headers["X-CNPJ-Status"] = "ok" if resultado["cnpj_ok"] else "indisponivel"
        response.headers["X-Parcial"] = "true" if resultado["parcial"] else "false"
        return response
    finally:
        shutil.rmtree(pasta_temp, ignore_errors=True)


@app.route('/gerar_multiplos', methods=['POST'])
def rota_multiplos():
    dados = request.get_json(silent=True) or {}
    lista_bruta = dados.get('cnpjs', [])
    nome_rep = dados.get('nome_representante', '')
    codigo_rep = dados.get('codigo_representante', '')

    lista_cnpjs = list(dict.fromkeys(
        c for c in (re.sub(r'\D', '', str(x or '')) for x in lista_bruta) if len(c) == 14
    ))
    if not lista_cnpjs:
        return jsonify({"erro": "cnpj_invalido", "mensagem": "Insira pelo menos um CNPJ válido."}), 400

    pasta_lote = tempfile.mkdtemp(dir="./temp")
    sem_cnpj_pdf = []
    teve_parcial = False

    try:
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for idx, cnpj in enumerate(lista_cnpjs):
                caminho_arquivo, erro = gerar_excel(cnpj, pasta_lote, nome_rep, codigo_rep)
                if erro == "creditos":
                    return jsonify({"erro": "creditos"}), 400
                elif erro == "servidor" or not caminho_arquivo:
                    return jsonify({"erro": "servidor"}), 500

                nome_seguro_pasta = os.path.basename(caminho_arquivo).removesuffix("_cadastro.xlsx")
                pasta_cliente = f"{nome_seguro_pasta}_{cnpj}"
                resultado = montar_pacote_cliente(zf, pasta_cliente, cnpj, caminho_arquivo)

                if resultado.get("erro") == "creditos":
                    return jsonify({"erro": "creditos"}), 400
                if resultado.get("erro") == "autorizacao":
                    return jsonify({
                        "erro": "autorizacao",
                        "mensagem": resultado.get("detalhe") or "Chave de API sem permissão na API v2."
                    }), 403

                if not resultado["cnpj_ok"]:
                    sem_cnpj_pdf.append(cnpj)
                if resultado["parcial"]:
                    teve_parcial = True

                if idx < len(lista_cnpjs) - 1:
                    time.sleep(0.5)

        zip_buffer.seek(0)
        response = send_file(
            zip_buffer,
            mimetype="application/zip",
            as_attachment=True,
            download_name="cadastros_multiplos.zip",
        )
        response.headers["X-CNPJ-Status"] = "indisponivel" if sem_cnpj_pdf else "ok"
        response.headers["X-Parcial"] = "true" if teve_parcial else "false"
        return response
    finally:
        shutil.rmtree(pasta_lote, ignore_errors=True)


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)
