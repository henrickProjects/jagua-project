from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta
from xml.sax.saxutils import escape
import io
import os
import time
import re
import shutil
import tempfile
import threading
import zipfile
import requests
from openpyxl import load_workbook
from dotenv import load_dotenv
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

load_dotenv()  # Carrega as variáveis do arquivo .env localmente

app = Flask(__name__)
CORS(
    app,
    expose_headers=[
        "Content-Disposition",
        "X-IE-Status",
        "X-IE-Motivo",
        "X-CNPJ-Status",
        "X-IE-Indisponiveis",
        "X-Parcial",
    ],
)

# ================= CONFIGURAÇÕES =================
API_KEY = (os.environ.get("API_KEY") or "").strip()
ARQUIVO_MODELO = "SUPERMERCADO PONTO CERTO_CADASTRO (1).xlsx"

# Opcional no Render: ex. "45d" (padrão da API), "7d", "1d" ou "5m"
CNPJA_CERT_MAX_AGE = os.environ.get("CNPJA_CERT_MAX_AGE", "").strip()
# =================================================

os.makedirs("./temp", exist_ok=True)
_cache_rfb = threading.local()


# ---------- BLOCO ORIGINAL DA PLANILHA ----------
def consultar_cnpj(cnpj):
    url = f"https://api.cnpja.com/office/{cnpj}?registrations=PR"
    headers = {"Authorization": API_KEY}
    try:
        response = requests.get(url, headers=headers, timeout=25)
        if response.status_code == 200:
            dados = response.json()
            if not hasattr(_cache_rfb, "por_cnpj"):
                _cache_rfb.por_cnpj = {}
            _cache_rfb.por_cnpj[cnpj] = dados
            return dados, None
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
# ------------------------------------------------


# ---------- HELPERS PARA O PDF DA INSCRIÇÃO ESTADUAL ----------
def formatar_cnae_codigo(codigo):
    d = re.sub(r"\D", "", str(codigo or ""))
    if len(d) == 7:
        return f"{d[:4]}-{d[4]}/{d[5:]}"
    return str(codigo or "")


def formatar_cnae_texto(item):
    if not isinstance(item, dict):
        return ""
    cod = formatar_cnae_codigo(item.get("code") or item.get("id"))
    desc = str(item.get("label") or item.get("text") or "").strip()
    if cod and desc:
        return f"{cod} - {desc}"
    return cod or desc


def formatar_data_iso_br(iso_string):
    if not iso_string:
        return "Não informado"
    try:
        dt = datetime.fromisoformat(str(iso_string).replace("Z", "+00:00"))
        dt_br = dt.astimezone(timezone(timedelta(hours=-3)))
        return dt_br.strftime("%d/%m/%Y às %H:%M:%S")
    except ValueError:
        return str(iso_string)


def baixar_comprovante_cnpja(cnpj_limpo, codigo_certificado):
    """Emite o PDF oficial pela API v2 (usado para o Cartão CNPJ)."""
    if not API_KEY:
        return None, "autorizacao", "API_KEY não configurada."

    url = f"https://api.cnpja.com/v2/establishments/{cnpj_limpo}/dossier"
    headers = {"Authorization": API_KEY, "Accept": "application/pdf"}
    params = {"certificates": codigo_certificado}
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
            erro_json = response.json()
        except ValueError:
            pass
        codigo_erro = erro_json.get("code", "")

        if response.status_code == 404:
            print(f"[DOSSIER 404] {cnpj_limpo} {codigo_certificado}: {codigo_erro}")
            return None, "sem_registro", codigo_erro or "ESTABLISHMENT_DOSSIER_EMPTY"

        if response.status_code == 402:
            print(f"[DOSSIER 402] {cnpj_limpo} {codigo_certificado}: {codigo_erro}")
            return None, "creditos", codigo_erro or "QUOTA_EXCEEDED"

        if response.status_code in (401, 403):
            detalhe = codigo_erro or erro_json.get("message", "") or response.text[:200]
            print(f"[DOSSIER {response.status_code}] {cnpj_limpo} {codigo_certificado}: {detalhe}")
            return None, "autorizacao", f"HTTP {response.status_code}: {detalhe}"

        if response.status_code == 504:
            print(f"[DOSSIER 504] {cnpj_limpo} {codigo_certificado}: timeout na API")
            return None, "timeout", "REQUEST_TIMED_OUT"

        print(f"[DOSSIER {response.status_code}] {cnpj_limpo} {codigo_certificado}: {response.text[:200]}")
        return None, "erro", f"HTTP_{response.status_code}"

    except requests.RequestException as e:
        print(f"[DOSSIER EXC] {cnpj_limpo} {codigo_certificado}: {e}")
        return None, "erro", str(e)


def gerar_pdf_ie_completo(cnpj_limpo, dados_v2, dados_rfb):
    """
    Gera PDF em tabela combinando a Inscrição Estadual (CCC DETAILED)
    com contato e atividades secundárias da Receita Federal.
    """
    state_registry = dados_v2.get("stateRegistry") or {}
    registrations = state_registry.get("registrations") or []
    tax_restrictions = state_registry.get("taxRestrictions") or []

    # Prioriza inscrição habilitada; se nenhuma estiver, exibe a primeira para constar status
    reg = next((r for r in registrations if r.get("isEnabled")), registrations[0])

    ie_numero = str(reg.get("number") or "Não informado")
    ie_uf = str(reg.get("state") or "")
    tipo_obj = reg.get("type") or {}
    tipo_ie = tipo_obj.get("label") or tipo_obj.get("code") or "Não informado"

    habilitada = reg.get("isEnabled")
    status_date = formatar_data(reg.get("statusDate", ""))
    situacao_texto = "Ativo / Habilitado" if habilitada else "Inabilitado / Inativo"
    if status_date:
        situacao_texto += f" - Desde {status_date}"

    if reg.get("hasRestriction"):
        restricao_ie = "Sim (possui restrição como destinatário na UF)"
    else:
        restricao_ie = "Sem restrição"

    if tax_restrictions:
        bloqueios = ", ".join(
            f"{b.get('issuer', '?')} bloqueia {b.get('recipient', '?')}"
            for b in tax_restrictions
        )
        restricao_ie += f" | Bloqueios interestaduais: {bloqueios}"

    sublimite = "Sim" if reg.get("hasExceededSublimit") else "Não"
    inicio_atv = formatar_data(reg.get("activityStartDate", "")) or "Não informado"
    fim_atv = formatar_data(reg.get("activityEndDate", ""))

    # Documentos fiscais autorizados (NF-e, NFC-e, CT-e etc.)
    dfe_lista = reg.get("authorizedTaxDocuments") or []
    dfe_texto = ", ".join(
        str(d.get("label") or d.get("code") or "")
        for d in dfe_lista
        if isinstance(d, dict) and (d.get("label") or d.get("code"))
    ) or "Nenhum informado"

    # Nome empresarial, contato e fallback de endereço vindos da consulta /office já feita
    empresa_rfb = (dados_rfb or {}).get("company") or {}
    razao_social = (
        empresa_rfb.get("name")
        or (dados_v2.get("company") or {}).get("name")
        or dados_v2.get("legalName")
        or "Não informado"
    )

    end_ie = reg.get("address") or {}
    end_rfb = (dados_rfb or {}).get("address") or {}
    rua = end_ie.get("street") or end_rfb.get("street") or ""
    numero = end_ie.get("number") or end_rfb.get("number") or ""
    bairro = end_ie.get("district") or end_rfb.get("district") or ""
    cidade = end_ie.get("city") or end_rfb.get("city") or ""
    uf_end = end_ie.get("state") or end_rfb.get("state") or ie_uf
    cep_raw = end_ie.get("postalCode") or end_ie.get("zip") or end_rfb.get("zip") or ""
    cep_fmt = formatar_cep(cep_raw) if cep_raw else ""

    linha_end_1 = ", ".join(p for p in [rua, numero] if p)
    if bairro:
        linha_end_1 = f"{linha_end_1}. {bairro}" if linha_end_1 else bairro
    linha_end_2 = " - ".join(p for p in [f"{cep_fmt} {cidade}".strip(), uf_end] if p)
    endereco_texto = "\n".join(p for p in [linha_end_1, linha_end_2] if p) or "Não informado"

    telefones = (dados_rfb or {}).get("phones") or []
    telefone = (
        f"({telefones[0].get('area', '')}) {telefones[0].get('number', '')}".strip()
        if telefones
        else "Não informado"
    )
    emails = (dados_rfb or {}).get("emails") or []
    email = emails[0].get("address") if emails else "Não informado"

    # Atividade principal: prioriza a do CCC DETAILED; se ausente, usa a da Receita
    cnae_principal = formatar_cnae_texto(reg.get("primaryActivity"))
    origem_cnae_princ = "CCC/SEFAZ"
    if not cnae_principal:
        cnae_principal = formatar_cnae_texto((dados_rfb or {}).get("mainActivity"))
        origem_cnae_princ = "Receita Federal"
    if not cnae_principal:
        cnae_principal = "Não informado"
        origem_cnae_princ = ""

    # Atividades secundárias: o CCC não fornece esse campo, então busca da Receita Federal
    secundarias_raw = (dados_rfb or {}).get("sideActivities") or dados_v2.get("secondaryActivities") or []
    secundarias = [formatar_cnae_texto(item) for item in secundarias_raw]
    secundarias = [s for s in secundarias if s]
    print(f"[IE PDF] {cnpj_limpo}: cnae_princ_origem={origem_cnae_princ}, qtd_sec={len(secundarias)}")

    # Estilos
    azul_escuro = colors.HexColor("#003366")
    cinza_secao = colors.HexColor("#d1d5db")
    cinza_label = colors.HexColor("#f3f4f6")
    cinza_borda = colors.HexColor("#cbd5e1")
    texto_normal = colors.HexColor("#111827")

    s_titulo = ParagraphStyle("titulo", fontName="Helvetica-Bold", fontSize=13, leading=16, textColor=colors.white, alignment=1)
    s_secao = ParagraphStyle("secao", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=azul_escuro, alignment=1)
    s_label = ParagraphStyle("label", fontName="Helvetica-Bold", fontSize=8.5, leading=11, textColor=azul_escuro)
    s_valor = ParagraphStyle("valor", fontName="Helvetica", fontSize=8.5, leading=11.5, textColor=texto_normal)
    s_valor_bold = ParagraphStyle("valor_bold", fontName="Helvetica-Bold", fontSize=9, leading=11.5, textColor=texto_normal)
    s_nota = ParagraphStyle("nota", fontName="Helvetica", fontSize=7.2, leading=9.5, textColor=colors.HexColor("#4b5563"))

    def p(txt, style=s_valor):
        return Paragraph(escape(str(txt)).replace("\n", "<br/>"), style)

    larguras = [4.4 * cm, 4.9 * cm, 3.8 * cm, 5.5 * cm]  # soma = 18.6 cm (A4 com margens de 1.2 cm)
    linhas = [
        [p("Cadastro de Inscrição Estadual (CCC / Receita Federal)", s_titulo), "", "", ""],
        [p("Informações do Contribuinte", s_secao), "", "", ""],
        [p("Inscrição Estadual", s_label), p(f"{ie_numero}" + (f" ({ie_uf})" if ie_uf else ""), s_valor_bold), p("Inscrição CNPJ", s_label), p(formatar_cnpj(cnpj_limpo), s_valor_bold)],
        [p("Nome Empresarial", s_label), p(razao_social, s_valor_bold), "", ""],
        [p("Endereço", s_label), p(endereco_texto), "", ""],
        [p("Telefone", s_label), p(telefone), "", ""],
        [p("E-mail", s_label), p(email), "", ""],
        [p(f"Atividade Econômica Principal ({origem_cnae_princ})" if origem_cnae_princ else "Atividade Econômica Principal", s_label), p(cnae_principal), "", ""],
        [p("Tipo de Inscrição", s_label), p(tipo_ie), "", ""],
        [p("Início das Atividades", s_label), p(inicio_atv + (f" (Encerrada em {fim_atv})" if fim_atv else "")), "", ""],
        [p("Situação Cadastral (IE)", s_label), p(situacao_texto, s_valor_bold), "", ""],
        [p("Restrição Fiscal", s_label), p(restricao_ie), "", ""],
        [p("DF-e Habilitados", s_label), p(dfe_texto), "", ""],
        [p("Sublimite Simples Excedido", s_label), p(sublimite), "", ""],
    ]

    estilos_tabela = [
        ("SPAN", (0, 0), (3, 0)),
        ("BACKGROUND", (0, 0), (3, 0), azul_escuro),
        ("SPAN", (0, 1), (3, 1)),
        ("BACKGROUND", (0, 1), (3, 1), cinza_secao),
        ("BACKGROUND", (0, 2), (0, 2), cinza_label),
        ("BACKGROUND", (2, 2), (2, 2), cinza_label),
        ("GRID", (0, 0), (-1, -1), 0.5, cinza_borda),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
    ]

    # Aplica SPAN e fundo cinza nas linhas de campo único (linhas 3 até o fim antes das secundárias)
    for r in range(3, len(linhas)):
        estilos_tabela.append(("SPAN", (1, r), (3, r)))
        estilos_tabela.append(("BACKGROUND", (0, r), (0, r), cinza_label))

    # Atividades econômicas secundárias: uma linha por CNAE para paginar com segurança
    linha_sec_header = len(linhas)
    linhas.append([p("Atividade(s) Econômica(s) Secundária(s) — Receita Federal", s_secao), "", "", ""])
    estilos_tabela.append(("SPAN", (0, linha_sec_header), (3, linha_sec_header)))
    estilos_tabela.append(("BACKGROUND", (0, linha_sec_header), (3, linha_sec_header), cinza_secao))

    if secundarias:
        for atv in secundarias:
            idx = len(linhas)
            linhas.append([p(atv), "", "", ""])
            estilos_tabela.append(("SPAN", (0, idx), (3, idx)))
    else:
        idx = len(linhas)
        linhas.append([p("Nenhuma atividade secundária informada."), "", "", ""])
        estilos_tabela.append(("SPAN", (0, idx), (3, idx)))

    if len(registrations) > 1:
        idx_extra_hdr = len(linhas)
        linhas.append([p("Outras Inscrições Encontradas na UF", s_secao), "", "", ""])
        estilos_tabela.append(("SPAN", (0, idx_extra_hdr), (3, idx_extra_hdr)))
        estilos_tabela.append(("BACKGROUND", (0, idx_extra_hdr), (3, idx_extra_hdr), cinza_secao))
        for extra in registrations:
            if extra is reg:
                continue
            status_ex = "Habilitado" if extra.get("isEnabled") else "Inabilitado"
            txt_ex = f"IE: {extra.get('number', '')} ({extra.get('state', '')}) — {status_ex}"
            idx_ex = len(linhas)
            linhas.append([p(txt_ex), "", "", ""])
            estilos_tabela.append(("SPAN", (0, idx_ex), (3, idx_ex)))

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=1.2 * cm,
        rightMargin=1.2 * cm,
        topMargin=1.2 * cm,
        bottomMargin=1.2 * cm,
        title=f"Inscricao Estadual - {cnpj_limpo}",
    )

    tabela = Table(linhas, colWidths=larguras, repeatRows=0)
    tabela.setStyle(TableStyle(estilos_tabela))

    atualizado_ccc = formatar_data_iso_br(reg.get("updatedAt") or state_registry.get("updatedAt"))
    gerado_em = datetime.now(timezone(timedelta(hours=-3))).strftime("%d/%m/%Y às %H:%M:%S")
    rodape = (
        f"Fonte estadual: CCC via API CNPJá (atualizado em {atualizado_ccc}). "
        f"Atividades secundárias, telefone e e-mail: Receita Federal (podem diferir do cadastro estadual se houver alteração pendente). "
        f"Campos exclusivos da SEFA-PR (Código SRP, Regime de Pagamento, Características e Formas de Atuação) não constam no CCC. "
        f"Documento auxiliar gerado em {gerado_em} (horário de Brasília) — reprodução sem fé pública."
    )

    elementos = [tabela, Spacer(1, 0.35 * cm), p(rodape, s_nota)]
    doc.build(elementos)
    return buffer.getvalue()


def obter_pdf_ie_completo(cnpj_limpo, dados_rfb):
    """Consulta o CCC no modo DETAILED e devolve o PDF completo montado."""
    if not API_KEY:
        return None, "autorizacao", "API_KEY não configurada."

    url = f"https://api.cnpja.com/v2/establishments/{cnpj_limpo}"
    headers = {"Authorization": API_KEY}
    params = {
        "expand": "stateRegistry",
        "stateRegistry.view": "DETAILED",
    }
    if CNPJA_CERT_MAX_AGE:
        params["stateRegistry.maxAge"] = CNPJA_CERT_MAX_AGE

    try:
        response = requests.get(url, headers=headers, params=params, timeout=45)

        if response.status_code in (200, 206):
            dados_v2 = response.json()
            state_registry = dados_v2.get("stateRegistry") or {}
            registrations = state_registry.get("registrations") or []

            if not registrations:
                # Em 206, a UF pode não ter respondido a tempo; não conclui que não tem IE
                if response.status_code == 206:
                    print(f"[IE DETAILED 206 SEM REG] {cnpj_limpo}")
                    return None, "erro", "PARCIAL_SEM_IE_CACHE"
                print(f"[IE DETAILED] {cnpj_limpo}: sem inscrição estadual no CCC.")
                return None, "sem_registro", "SEM_REGISTRO_CCC"

            pdf_bytes = gerar_pdf_ie_completo(cnpj_limpo, dados_v2, dados_rfb)
            status = "parcial" if response.status_code == 206 else "ok"
            return pdf_bytes, status, None

        erro_json = {}
        try:
            erro_json = response.json()
        except ValueError:
            pass
        codigo_erro = erro_json.get("code", "")

        if response.status_code == 404:
            print(f"[IE DETAILED 404] {cnpj_limpo}: {codigo_erro}")
            return None, "sem_registro", codigo_erro or "ESTABLISHMENT_NOT_FOUND"

        if response.status_code == 402:
            print(f"[IE DETAILED 402] {cnpj_limpo}: {codigo_erro}")
            return None, "creditos", codigo_erro or "QUOTA_EXCEEDED"

        if response.status_code in (401, 403):
            detalhe = codigo_erro or erro_json.get("message", "") or response.text[:200]
            print(f"[IE DETAILED {response.status_code}] {cnpj_limpo}: {detalhe}")
            return None, "autorizacao", f"HTTP {response.status_code}: {detalhe}"

        print(f"[IE DETAILED {response.status_code}] {cnpj_limpo}: {response.text[:200]}")
        return None, "erro", f"HTTP_{response.status_code}"

    except requests.RequestException as e:
        print(f"[IE DETAILED EXC] {cnpj_limpo}: {e}")
        return None, "erro", str(e)


def buscar_pdfs_cliente(cnpj_limpo, dados_rfb):
    """Baixa Cartão CNPJ oficial e monta PDF completo da IE em paralelo."""
    with ThreadPoolExecutor(max_workers=2) as executor:
        fut_cnpj = executor.submit(baixar_comprovante_cnpja, cnpj_limpo, "RFB_REGISTRATION")
        fut_ie = executor.submit(obter_pdf_ie_completo, cnpj_limpo, dados_rfb)
        return fut_cnpj.result(), fut_ie.result()


def montar_pacote_cliente(zf, pasta_prefixo, cnpj_limpo, caminho_excel):
    """Adiciona planilha original + Cartão CNPJ PDF + Inscrição Estadual PDF completa ao ZIP."""
    nome_excel = os.path.basename(caminho_excel)
    nome_seguro = nome_excel.removesuffix("_cadastro.xlsx")
    base = f"{pasta_prefixo}/" if pasta_prefixo else ""

    # Coleta os dados já buscados na mesma thread por gerar_excel()
    dados_rfb = getattr(_cache_rfb, "por_cnpj", {}).pop(cnpj_limpo, {})

    zf.write(caminho_excel, arcname=f"{base}{nome_excel}")

    (pdf_cnpj, status_cnpj, msg_cnpj), (pdf_ie, status_ie, msg_ie) = buscar_pdfs_cliente(cnpj_limpo, dados_rfb)

    if status_cnpj == "creditos" or status_ie == "creditos":
        return {"erro": "creditos"}
    if status_cnpj == "autorizacao":
        return {"erro": "autorizacao", "detalhe": msg_cnpj}
    if status_ie == "autorizacao":
        return {"erro": "autorizacao", "detalhe": msg_ie}

    if pdf_cnpj:
        zf.writestr(f"{base}{nome_seguro}_cartao_cnpj.pdf", pdf_cnpj)
    if pdf_ie:
        zf.writestr(f"{base}{nome_seguro}_inscricao_estadual.pdf", pdf_ie)

    return {
        "erro": None,
        "nome_seguro": nome_seguro,
        "cnpj_ok": pdf_cnpj is not None,
        "ie_ok": pdf_ie is not None,
        "ie_motivo": "sem_registro" if status_ie == "sem_registro" else ("ok" if pdf_ie else "erro_download"),
        "parcial": status_cnpj == "parcial" or status_ie == "parcial",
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
        response.headers["X-IE-Status"] = "ok" if resultado["ie_ok"] else "indisponivel"
        response.headers["X-IE-Motivo"] = resultado["ie_motivo"]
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
    sem_ie = []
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

                if not resultado["ie_ok"]:
                    sem_ie.append(cnpj)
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
        response.headers["X-IE-Indisponiveis"] = ",".join(sem_ie)
        response.headers["X-CNPJ-Status"] = "indisponivel" if sem_cnpj_pdf else "ok"
        response.headers["X-Parcial"] = "true" if teve_parcial else "false"
        return response
    finally:
        shutil.rmtree(pasta_lote, ignore_errors=True)


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)
