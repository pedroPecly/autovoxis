"""
🏥 AUTO VOXIS — FORMATADOR + CARGA AUTOMÁTICA NO VOXIS
-------------------------------------------------------
Fase 1 · Formatação  — gera as 4 variantes dos CSVs a partir dos originais
Fase 2 · Automação   — sobe cada arquivo no VOXIS via Selenium

Autor: Pedro Henrique
"""

import os
import io
import gc
import re
import csv
import stat
import math
import json
import time
import shutil
import zipfile
import threading
import queue
import subprocess
import xml.etree.ElementTree as ET
from html.parser import HTMLParser
from decimal import Decimal
import tkinter as tk
from tkinter import filedialog, messagebox
from datetime import datetime, date, time as dt_time, timedelta

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException,
    StaleElementReferenceException, WebDriverException,
)

# ══════════════════════════════════════════════════════════════════
# CAMINHOS PADRÃO
# ══════════════════════════════════════════════════════════════════
_BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
DIR_ENTRADA  = os.path.join(_BASE_DIR, "voxis", "entrada")
DIR_SAIDA    = os.path.join(_BASE_DIR, "voxis", "saida")
ARQUIVO_CONF = os.path.join(_BASE_DIR, "voxis_config.json")

# Garante que as pastas de trabalho existem ao iniciar
os.makedirs(DIR_ENTRADA, exist_ok=True)
os.makedirs(DIR_SAIDA,   exist_ok=True)

# ══════════════════════════════════════════════════════════════════
# PASSOS DO PROCESSO — gerados dinamicamente a partir da config
# ══════════════════════════════════════════════════════════════════
def _gerar_passos(tabelas: list) -> list:
    passos = []
    pid = 1
    for tabela in tabelas:
        slug = tabela.replace("-", "")
        for transacao, verbo in (("I", "INCLUIR"), ("A", "ALTERAR")):
            passos.append({
                "id":        pid,
                "transacao": transacao,
                "tab_preco": tabela,
                "pasta":     f"{pid:02d}_{verbo.lower()}_{slug}",
                "label":     f"{pid} · {verbo} — {tabela}",
            })
            pid += 1
    return passos

PASSOS: list = []   # preenchido após carregar config

# ══════════════════════════════════════════════════════════════════
# CONFIGURAÇÃO  (voxis_config.json — ignorado pelo git)
# ══════════════════════════════════════════════════════════════════
def _natural_sort_key(s):
    """Ordenação natural (ex: 1, 2, 10) no lugar de alfabética (1, 10, 2)"""
    return [int(c) if c.isdigit() else c.lower() for c in re.split(r'(\d+)', s)]

# Chaves obrigatórias — valores vivem exclusivamente no voxis_config.json
_CHAVES_CONFIG = (
    "url_sistema",
    "usuario",
    "senha",
    "timeout_aguarde",
    "servico",
    "menu_administracao_id",
    "frame_conteudo",
    "tabelas_preco",
)

def _carregar_config() -> dict:
    if not os.path.exists(ARQUIVO_CONF):
        raise FileNotFoundError(
            f"Arquivo de configuração não encontrado: {ARQUIVO_CONF}\n"
            "Crie o arquivo voxis_config.json com as chaves necessárias.\n"
            "Consulte o README_AUTOVOXIS.md para o modelo completo.")
    try:
        with open(ARQUIVO_CONF, "r", encoding="utf-8") as f:
            conf = json.load(f)
    except json.JSONDecodeError as ex:
        raise ValueError(f"voxis_config.json com JSON inválido: {ex}")

    faltando = [k for k in _CHAVES_CONFIG if k not in conf]
    if faltando:
        raise KeyError(
            f"Chave(s) ausente(s) no voxis_config.json: {', '.join(faltando)}\n"
            "Consulte o README_AUTOVOXIS.md para o modelo completo.")
    return conf

_config_error = None
try:
    CONF   = _carregar_config()
    PASSOS = _gerar_passos(CONF["tabelas_preco"])
except (FileNotFoundError, ValueError, KeyError) as _ex:
    _config_error = _ex
    CONF   = {}
    PASSOS = []

# ══════════════════════════════════════════════════════════════════
# ESTADO GLOBAL
# ══════════════════════════════════════════════════════════════════
log_queue             = queue.Queue()
ui                    = None
arquivos_selecionados = []
pasta_saida           = DIR_SAIDA

# — Automação —
_driver        = None
_stop_flag     = False
_pause_event   = threading.Event()
_pause_event.set()   # inicia "rodando"
_automation_on = False
ponto_retomada = None


# ══════════════════════════════════════════════════════════════════
# LOG
# ══════════════════════════════════════════════════════════════════
def _nivel(msg: str) -> str:
    m = msg.strip()
    if any(x in m for x in ("✅", "Concluído", "sucesso", "Login realizado", "OK")): return "ok"
    if any(x in m for x in ("❌", "CRÍTICO")):                                       return "erro"
    if any(x in m for x in ("⚠️", "Timeout")):                                      return "aviso"
    if any(x in m for x in ("⏳", "Aguard", "aguard", "Processan")):                return "aviso"
    if any(x in m for x in ("🚀","📁","📂","→","📋","🔑","📄","🎉","⏸","🛑","▶","🔄","🔎","ℹ️")): return "info"
    if "═" in m or "─" in m:                                                         return "dim"
    return "info"

def log(mensagem: str):
    hora = datetime.now().strftime("%H:%M:%S")
    print(f"[{hora}] {mensagem}")
    if ui:
        log_queue.put((mensagem, _nivel(mensagem)))


# ══════════════════════════════════════════════════════════════════
# INSPEÇÃO DE ENTRADA E CONVERSÃO EXCEL → CSV (PADRÃO VOXIS ';')
# ══════════════════════════════════════════════════════════════════
EXTENSOES_CSV     = (".csv",)
EXTENSOES_EXCEL   = (".xlsx", ".xls", ".xlsm")
EXTENSOES_ENTRADA = EXTENSOES_CSV + EXTENSOES_EXCEL

_COLUNAS_CHAVE_VOXIS = {
    "TIP_REGISTRO",
    "NUM_LINHA_ARQUIVO",
    "COD_OPERADORA",
    "IDT_SERVICO",
    "TAB_PRECO",
    "TIP_TRANSACAO",
    "TIP_MOVIMENTO",
    "FIM_REG",
}


def _arquivo_temporario_ou_ignorado(nome: str) -> bool:
    """Ignora arquivos temporários de lock do Excel (~$), ocultos e de sistema."""
    n = nome.strip()
    return (
        not n
        or n.startswith("~$")
        or n.startswith(".")
        or n.startswith(".tmp_")
        or n.lower() in ("desktop.ini", "thumbs.db")
    )


def _detectar_formato_arquivo(caminho: str) -> str:
    """
    Identifica o formato real inspecionando os magic bytes do cabeçalho binário
    antes de confiar apenas na extensão do arquivo.

    Retornos possíveis:
      - 'xlsx'        : OpenXML (.xlsx / .xlsm — container ZIP)
      - 'xls'         : Excel legado BIFF8 (.xls — container OLE2)
      - 'html_xls'    : Tabela HTML exportada por ERP com extensão .xls
      - 'xml_xls'     : XML Spreadsheet 2003 exportado com extensão .xls
      - 'texto_excel' : Texto delimitado salvo com extensão .xls/.xlsx
      - 'csv'         : Arquivo CSV textual padrão
    """
    try:
        with open(caminho, "rb") as f:
            cab = f.read(4096)
    except PermissionError:
        raise PermissionError(
            f"O arquivo '{os.path.basename(caminho)}' está em uso "
            "(provavelmente aberto no Excel). Feche-o e tente novamente."
        )

    if not cab:
        raise ValueError(f"Arquivo vazio (0 bytes): {os.path.basename(caminho)}")

    if cab.startswith(b"PK\x03\x04"):
        return "xlsx"
    if cab.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "xls"

    if cab.startswith((b"\xff\xfe", b"\xfe\xff")):
        amostra = cab.decode("utf-16", errors="ignore")
    else:
        amostra = cab.decode("latin-1", errors="ignore")

    amostra_limpa = amostra.lstrip("\ufeff \t\r\n").lower()
    if amostra_limpa.startswith(("<!doctype html", "<html", "<table", "<meta")) or (
        "<table" in amostra_limpa and "<tr" in amostra_limpa
    ):
        return "html_xls"
    if amostra_limpa.startswith("<?xml") and (
        "<workbook" in amostra_limpa or "spreadsheet" in amostra_limpa
    ):
        return "xml_xls"

    ext = os.path.splitext(caminho)[1].lower()
    if ext in EXTENSOES_EXCEL:
        return "texto_excel"
    return "csv"


def _extrair_zeros_mascara(number_format: str) -> int:
    """
    Detecta máscaras numéricas de preenchimento com zeros no Excel (ex: '000', '00000000')
    para preservar zeros à esquerda em códigos numéricos formatados na planilha.
    """
    if not number_format:
        return 0
    secao_positiva = str(number_format).split(";")[0].strip()
    secao_limpa = re.sub(r"\[[^\]]*\]", "", secao_positiva).strip().strip('"')
    if re.fullmatch(r"0{2,}", secao_limpa):
        return len(secao_limpa)
    return 0


def _formatar_valor_celula(valor, number_format: str = "") -> str:
    """
    Converte um valor nativo de célula Excel para string limpa compatível com CSV VOXIS:
      - Datas/timestamps → DDMMYYYY (8 dígitos sem barras)
      - Floats inteiros (ex: 77.0, 10101020.0) → inteiro puro ('77', '10101020')
      - Máscaras de zero à esquerda (ex: '000') → preserva zeros ('077')
      - Floats decimais → representação exata sem notação científica
      - Strings → remove quebras de linha/tabs internas e espaços extremos
    """
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return "1" if valor else "0"
    if isinstance(valor, datetime):
        return valor.strftime("%d%m%Y")
    if isinstance(valor, date):
        return valor.strftime("%d%m%Y")
    if isinstance(valor, dt_time):
        return valor.strftime("%H%M%S")
    if isinstance(valor, int):
        zeros = _extrair_zeros_mascara(number_format)
        txt = str(valor)
        return txt.zfill(zeros) if (zeros and valor >= 0) else txt
    if isinstance(valor, float):
        if math.isnan(valor) or math.isinf(valor):
            return ""
        if valor.is_integer():
            iv = int(valor)
            zeros = _extrair_zeros_mascara(number_format)
            txt = str(iv)
            return txt.zfill(zeros) if (zeros and iv >= 0) else txt
        d = Decimal(str(round(valor, 10))).normalize()
        return format(d, "f")

    return (
        str(valor)
        .replace("\r\n", " ")
        .replace("\r", " ")
        .replace("\n", " ")
        .replace("\t", " ")
        .strip()
    )


def _tem_colunas_voxis(linhas_amostra: list) -> bool:
    """Verifica se alguma das primeiras linhas contém cabeçalhos típicos do VOXIS."""
    for linha in linhas_amostra[:5]:
        tokens = {c.strip().upper() for c in linha if c and c.strip()}
        if tokens & _COLUNAS_CHAVE_VOXIS:
            return True
    return False


def _ler_xlsx_openpyxl(caminho: str) -> list:
    """Leitura otimizada (.xlsx / .xlsm) via openpyxl em buffer de memória (sem travar arquivo no Windows)."""
    import openpyxl

    with open(caminho, "rb") as fh:
        buffer_mem = io.BytesIO(fh.read())

    wb = openpyxl.load_workbook(buffer_mem, read_only=True, data_only=True)
    try:
        abas_validas = []
        aba_escolhida = None

        for nome_aba in wb.sheetnames:
            ws = wb[nome_aba]
            amostra = []
            gen_amostra = ws.iter_rows(values_only=False)
            try:
                for row in gen_amostra:
                    vals = [
                        _formatar_valor_celula(
                            getattr(c, "value", None),
                            getattr(c, "number_format", "") or "",
                        )
                        for c in row
                    ]
                    if any(v != "" for v in vals):
                        amostra.append(vals)
                        if len(amostra) >= 5:
                            break
            finally:
                gen_amostra.close()
            if amostra:
                abas_validas.append((nome_aba, _tem_colunas_voxis(amostra)))

        if not abas_validas:
            raise ValueError("Planilha Excel não possui abas com dados")

        for nome_aba, eh_voxis in abas_validas:
            if eh_voxis:
                aba_escolhida = nome_aba
                break
        if aba_escolhida is None:
            aba_escolhida = abas_validas[0][0]

        if len(abas_validas) > 1:
            log(f"  ℹ️ Múltiplas abas preenchidas em '{os.path.basename(caminho)}' — usando '{aba_escolhida}'")

        ws = wb[aba_escolhida]
        linhas = []
        for row in ws.iter_rows(values_only=False):
            linhas.append([
                _formatar_valor_celula(
                    getattr(c, "value", None),
                    getattr(c, "number_format", "") or "",
                )
                for c in row
            ])
        return linhas
    finally:
        wb.close()
        buffer_mem.close()


def _indice_coluna_excel(ref_celula: str) -> int:
    """Converte referência de célula OpenXML (ex: 'C12', 'AA1') para índice 0-based."""
    letras = ""
    for ch in ref_celula:
        if ch.isalpha():
            letras += ch.upper()
        else:
            break
    idx = 0
    for ch in letras:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(idx - 1, 0)


def _ler_xlsx_stdlib_fallback(caminho: str) -> list:
    """
    Fallback nativo em Python puro (zipfile + ElementTree) para leitura de .xlsx
    caso o ambiente seja executado fora do venv sem openpyxl instalado.
    """
    ns_main = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    datas_builtin = {14, 15, 16, 17, 22, 27, 30, 36, 45, 46, 47, 50, 57}

    with open(caminho, "rb") as fh:
        buffer_mem = io.BytesIO(fh.read())

    with zipfile.ZipFile(buffer_mem, "r") as zf:
        nomes_zip = set(zf.namelist())

        # 1. Shared strings
        shared_strings = []
        if "xl/sharedStrings.xml" in nomes_zip:
            raiz_ss = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in raiz_ss.findall("s:si", ns_main):
                partes = [t.text or "" for t in si.findall(".//s:t", ns_main)]
                shared_strings.append("".join(partes))

        # 2. Estilos numéricos (datas e zeros à esquerda)
        estilos_xf = []
        if "xl/styles.xml" in nomes_zip:
            raiz_st = ET.fromstring(zf.read("xl/styles.xml"))
            num_fmts = {}
            for nf in raiz_st.findall(".//s:numFmts/s:numFmt", ns_main):
                nf_id = int(nf.attrib.get("numFmtId", "0"))
                num_fmts[nf_id] = nf.attrib.get("formatCode", "")
            for xf in raiz_st.findall(".//s:cellXfs/s:xf", ns_main):
                nf_id = int(xf.attrib.get("numFmtId", "0"))
                codigo = num_fmts.get(nf_id, "")
                limpo = re.sub(r"\[[^\]]*\]", "", codigo).lower()
                eh_data = (nf_id in datas_builtin) or (
                    any(k in limpo for k in ("yy", "dd", "mm"))
                    and not re.fullmatch(r"[0#.,;%\s-]+", limpo or "0")
                )
                estilos_xf.append((eh_data, codigo))

        # 3. Localiza a primeira worksheet disponível
        planilhas = sorted(
            n for n in nomes_zip
            if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
        )
        if not planilhas:
            raise ValueError("Estrutura .xlsx inválida (nenhuma worksheet encontrada)")

        epoca_excel = datetime(1899, 12, 30)
        linhas = []
        raiz_ws = ET.fromstring(zf.read(planilhas[0]))

        for row_el in raiz_ws.findall(".//s:sheetData/s:row", ns_main):
            mapa_cols = {}
            max_col = -1
            for idx_seq, c_el in enumerate(row_el.findall("s:c", ns_main)):
                ref = c_el.attrib.get("r", "")
                col_idx = _indice_coluna_excel(ref) if ref else idx_seq
                max_col = max(max_col, col_idx)

                tipo = c_el.attrib.get("t", "")
                estilo_idx = int(c_el.attrib.get("s", "0"))
                eh_data, cod_fmt = (
                    estilos_xf[estilo_idx]
                    if 0 <= estilo_idx < len(estilos_xf)
                    else (False, "")
                )

                v_el = c_el.find("s:v", ns_main)
                is_el = c_el.find("s:is", ns_main)

                if tipo == "s" and v_el is not None and v_el.text is not None:
                    s_idx = int(v_el.text)
                    val_str = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                elif tipo == "inlineStr" and is_el is not None:
                    val_str = "".join(t.text or "" for t in is_el.findall(".//s:t", ns_main))
                elif tipo == "b" and v_el is not None:
                    val_str = "1" if v_el.text == "1" else "0"
                elif tipo == "e":
                    val_str = ""
                elif v_el is not None and v_el.text is not None:
                    bruto = v_el.text.strip()
                    if tipo == "str":
                        val_str = _formatar_valor_celula(bruto)
                    else:
                        try:
                            num = float(bruto)
                            if eh_data and num > 0:
                                dt_val = epoca_excel + timedelta(days=num)
                                val_str = dt_val.strftime("%d%m%Y")
                            else:
                                val_str = _formatar_valor_celula(num, cod_fmt)
                        except ValueError:
                            val_str = _formatar_valor_celula(bruto)
                else:
                    val_str = ""

                mapa_cols[col_idx] = val_str

            if max_col >= 0:
                linhas.append([mapa_cols.get(i, "") for i in range(max_col + 1)])
        return linhas


def _ler_xls_legado(caminho: str) -> list:
    """Leitura de arquivos Excel binários legados (.xls BIFF8) via xlrd."""
    try:
        import xlrd
    except ImportError:
        raise RuntimeError(
            "Pacote 'xlrd' não encontrado para ler arquivo .xls legado. "
            "Instale com: pip install xlrd openpyxl"
        )

    with open(caminho, "rb") as fh:
        conteudo_bin = fh.read()

    wb = xlrd.open_workbook(file_contents=conteudo_bin)
    try:
        abas_validas = []
        for sh in wb.sheets():
            if sh.nrows == 0 or sh.ncols == 0:
                continue
            amostra = []
            for r in range(min(sh.nrows, 5)):
                vals = [str(sh.cell_value(r, c)).strip() for c in range(sh.ncols)]
                if any(vals):
                    amostra.append(vals)
            if amostra:
                abas_validas.append((sh, _tem_colunas_voxis(amostra)))

        if not abas_validas:
            raise ValueError("Planilha .xls não possui abas com dados")

        aba_escolhida = next(
            (sh for sh, eh_voxis in abas_validas if eh_voxis),
            abas_validas[0][0],
        )
        if len(abas_validas) > 1:
            log(f"  ℹ️ Múltiplas abas preenchidas em '{os.path.basename(caminho)}' — usando '{aba_escolhida.name}'")

        linhas = []
        for r in range(aba_escolhida.nrows):
            linha = []
            for c in range(aba_escolhida.ncols):
                ctype = aba_escolhida.cell_type(r, c)
                cval = aba_escolhida.cell_value(r, c)
                if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    linha.append("")
                elif ctype == xlrd.XL_CELL_DATE:
                    dt_val = xlrd.xldate_as_datetime(cval, wb.datemode)
                    linha.append(dt_val.strftime("%d%m%Y"))
                elif ctype == xlrd.XL_CELL_BOOLEAN:
                    linha.append("1" if cval else "0")
                elif ctype == xlrd.XL_CELL_NUMBER:
                    linha.append(_formatar_valor_celula(float(cval)))
                else:
                    linha.append(_formatar_valor_celula(str(cval)))
            linhas.append(linha)
        return linhas
    finally:
        wb.release_resources()


class _ExtratorTabelaHTML(HTMLParser):
    """Extrai linhas e células de arquivos .xls exportados como tabela HTML."""
    def __init__(self):
        super().__init__()
        self.linhas = []
        self._linha_atual = None
        self._celula_atual = None

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "tr":
            self._linha_atual = []
        elif t in ("td", "th") and self._linha_atual is not None:
            self._celula_atual = []

    def handle_data(self, data):
        if self._celula_atual is not None:
            self._celula_atual.append(data)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("td", "th") and self._celula_atual is not None and self._linha_atual is not None:
            self._linha_atual.append(_formatar_valor_celula("".join(self._celula_atual)))
            self._celula_atual = None
        elif t == "tr" and self._linha_atual is not None:
            if any(c != "" for c in self._linha_atual):
                self.linhas.append(self._linha_atual)
            self._linha_atual = None


def _ler_html_xls(caminho: str) -> list:
    conteudo = _ler_texto_flexivel(caminho)
    parser = _ExtratorTabelaHTML()
    parser.feed(conteudo)
    return parser.linhas


def _ler_xml_spreadsheet(caminho: str) -> list:
    """Lê arquivos .xls exportados no padrão XML Spreadsheet 2003."""
    conteudo = _ler_texto_flexivel(caminho)
    raiz = ET.fromstring(conteudo)
    linhas = []
    for elem in raiz.iter():
        if elem.tag.endswith("Row"):
            linha = []
            col_atual = 0
            for cell in elem:
                if not cell.tag.endswith("Cell"):
                    continue
                for attr_k, attr_v in cell.attrib.items():
                    if attr_k.endswith("Index"):
                        alvo = int(attr_v) - 1
                        while col_atual < alvo:
                            linha.append("")
                            col_atual += 1
                texto_cel = ""
                for sub in cell.iter():
                    if sub.tag.endswith("Data") and sub.text:
                        texto_cel = _formatar_valor_celula(sub.text)
                        break
                linha.append(texto_cel)
                col_atual += 1
            linhas.append(linha)
    return linhas


def _ler_texto_flexivel(caminho: str) -> str:
    """Lê arquivo texto detectando UTF-8 (com/sem BOM), UTF-16 ou Latin-1/CP1252."""
    with open(caminho, "rb") as f:
        dados = f.read()
    if dados.startswith((b"\xff\xfe", b"\xfe\xff")):
        return dados.decode("utf-16")
    try:
        return dados.decode("utf-8-sig")
    except UnicodeDecodeError:
        return dados.decode("latin-1")


def _ler_linhas_csv(caminho: str) -> list:
    """Lê linhas de um CSV garantindo compatibilidade com UTF-8, UTF-8-BOM e Latin-1."""
    caminho_real = garantir_arquivo_csv(caminho)
    return _ler_texto_flexivel(caminho_real).splitlines()


def _ler_texto_excel_delimitado(caminho: str) -> list:
    """Lê arquivos texto delimitados (; / TAB / ,) salvos com extensão .xls."""
    conteudo = _ler_texto_flexivel(caminho)
    linhas_brutas = [l for l in conteudo.splitlines() if l.strip()]
    if not linhas_brutas:
        return []
    primeira = linhas_brutas[0]
    contagens = {sep: primeira.count(sep) for sep in (";", "\t", ",")}
    delim = max(contagens, key=contagens.get) if max(contagens.values()) > 0 else ";"
    leitor = csv.reader(linhas_brutas, delimiter=delim)
    return [[_formatar_valor_celula(c) for c in row] for row in leitor]


def _extrair_matriz_excel(caminho: str, formato: str) -> list:
    """Despacha a leitura da planilha para o motor apropriado ao formato real."""
    if formato == "xlsx":
        try:
            return _ler_xlsx_openpyxl(caminho)
        except ImportError:
            return _ler_xlsx_stdlib_fallback(caminho)
    if formato == "xls":
        return _ler_xls_legado(caminho)
    if formato == "html_xls":
        return _ler_html_xls(caminho)
    if formato == "xml_xls":
        return _ler_xml_spreadsheet(caminho)
    if formato == "texto_excel":
        return _ler_texto_excel_delimitado(caminho)
    raise ValueError(f"Formato não suportado para conversão: {formato}")


def _normalizar_matriz_para_csv_voxis(linhas_brutas: list) -> tuple:
    """
    Normaliza a matriz extraída do Excel para o padrão estrito de divisão de colunas ';'
    esperado pelos formatadores do AutoVoxis (CMAT, MATR e CTHB):
      1. Remove linhas inteiramente em branco e colunas fantasmas à direita.
      2. Resgata planilhas onde o CSV inteiro ficou concentrado na Coluna A separado por ';'.
      3. Preserva ou reconstrói a 1ª coluna sequencial sem nome no cabeçalho
         (';TIP_REGISTRO;NUM_LINHA_ARQUIVO;...') exigida pelo parser de colunas.
      4. Garante contagem uniforme de colunas separadas por ';' em todas as linhas.

    Retorna (linhas_csv_formatadas, qtd_linhas_dados).
    """
    linhas_uteis = [
        [c.strip() for c in r]
        for r in linhas_brutas
        if any(c and c.strip() != "" for c in r)
    ]
    if not linhas_uteis:
        raise ValueError("A planilha Excel não contém registros válidos")

    # Caso especial: CSV salvo em Excel com tudo agrupado na Coluna A separado por ';'
    amostra_col_unica = linhas_uteis[:20]
    if (
        all(all(c == "" for c in r[1:]) for r in amostra_col_unica)
        and amostra_col_unica[0][0].count(";") >= 3
    ):
        linhas_uteis = [
            [_formatar_valor_celula(p) for p in r[0].split(";")]
            for r in linhas_uteis
        ]
    else:
        # Sanitiza eventual ';' interno em células de texto para não deslocar colunas
        linhas_uteis = [
            [c.replace(";", ",") for c in r]
            for r in linhas_uteis
        ]

    # Determina a última coluna efetivamente utilizada (descarta colunas fantasmas do Excel)
    max_col_idx = 0
    for r in linhas_uteis:
        for idx in range(len(r) - 1, -1, -1):
            if r[idx] != "":
                if idx > max_col_idx:
                    max_col_idx = idx
                break
    num_cols = max_col_idx + 1
    matriz = [(r + [""] * num_cols)[:num_cols] for r in linhas_uteis]

    # Alinhamento da 1ª coluna conforme padrão de exportação do banco / VOXIS:
    # No padrão VOXIS de entrada, o cabeçalho começa com ';TIP_REGISTRO;...' (col 0 vazia)
    # e as linhas de dados têm o sequencial na col 0 ('1;5;1;...').
    cab_upper = [c.upper() for c in matriz[0]]

    if len(cab_upper) > 1 and (
        cab_upper[1] == "TIP_REGISTRO"
        or (len(cab_upper) > 2 and cab_upper[2] == "NUM_LINHA_ARQUIVO")
    ):
        # Já possui a coluna 0 sequencial; garante cabeçalho vazio na posição 0
        matriz[0][0] = ""
        for seq_i, r in enumerate(matriz[1:], 1):
            if r[0] == "":
                r[0] = str(seq_i)
    elif (
        cab_upper[0] == "TIP_REGISTRO"
        or (len(cab_upper) > 1 and cab_upper[1] == "NUM_LINHA_ARQUIVO")
        or (cab_upper[0] != "" and bool(set(cab_upper) & _COLUNAS_CHAVE_VOXIS))
    ):
        # Planilha começa direto em TIP_REGISTRO na Coluna A → injeta coluna 0 padrão
        matriz[0] = [""] + matriz[0]
        for seq_i in range(1, len(matriz)):
            matriz[seq_i] = [str(seq_i)] + matriz[seq_i]

    linhas_csv = [";".join(r) for r in matriz]
    qtd_dados = max(len(linhas_csv) - 1, 0)
    return linhas_csv, qtd_dados


def converter_excel_para_csv(caminho_excel: str, caminho_csv_destino: str = None) -> tuple:
    """
    Converte um arquivo Excel (.xlsx, .xls, .xlsm ou variantes de ERP) para CSV
    separado por ';' seguindo o padrão exato do AutoVoxis, com escrita atômica.

    Retorna (caminho_csv_gerado, qtd_linhas_dados).
    """
    formato = _detectar_formato_arquivo(caminho_excel)
    if formato == "csv":
        return caminho_excel, max(len(_ler_texto_flexivel(caminho_excel).splitlines()) - 1, 0)

    if caminho_csv_destino is None:
        pasta_dest = os.path.dirname(os.path.abspath(caminho_excel))
        nome_base = os.path.splitext(os.path.basename(caminho_excel))[0]
        caminho_csv_destino = os.path.join(pasta_dest, f"{nome_base}.csv")

    os.makedirs(os.path.dirname(os.path.abspath(caminho_csv_destino)), exist_ok=True)

    matriz_bruta = _extrair_matriz_excel(caminho_excel, formato)
    linhas_csv, qtd_dados = _normalizar_matriz_para_csv_voxis(matriz_bruta)

    # Escrita atômica via arquivo temporário para evitar CSVs truncados
    pasta_dest = os.path.dirname(os.path.abspath(caminho_csv_destino))
    nome_tmp = f".tmp_{os.getpid()}_{threading.get_ident()}_{os.path.basename(caminho_csv_destino)}"
    caminho_tmp = os.path.join(pasta_dest, nome_tmp)

    conteudo_final = "\n".join(linhas_csv)
    try:
        # Tenta codificar em latin-1 quando compatível (padrão nativo VOXIS/SAUDI),
        # usando utf-8 apenas se houver caracteres fora do conjunto latin-1.
        try:
            conteudo_final.encode("latin-1")
            enc_saida = "latin-1"
        except UnicodeEncodeError:
            enc_saida = "utf-8"

        with open(caminho_tmp, "w", encoding=enc_saida, newline="") as f:
            f.write(conteudo_final)

        # Retry curto para contornar locks transitórios de antivírus/indexador no Windows
        for tentativa in range(4):
            try:
                os.replace(caminho_tmp, caminho_csv_destino)
                break
            except PermissionError:
                if tentativa == 3:
                    raise
                time.sleep(0.08)
    finally:
        if os.path.exists(caminho_tmp):
            try:
                os.remove(caminho_tmp)
            except OSError:
                pass

    return caminho_csv_destino, qtd_dados


def garantir_arquivo_csv(caminho: str) -> str:
    """
    Verifica se o arquivo informado é CSV real ou Excel (inclusive Excel renomeado para .csv).
    Caso seja Excel, converte automaticamente para CSV no padrão ';' sem criar subpastas extras.
    """
    formato = _detectar_formato_arquivo(caminho)
    ext = os.path.splitext(caminho)[1].lower()

    if formato == "csv" and ext == ".csv":
        return caminho

    pasta_arq = os.path.dirname(os.path.abspath(caminho))
    pasta_ent = os.path.abspath(DIR_ENTRADA)
    nome_base = os.path.splitext(os.path.basename(caminho))[0]
    em_entrada = os.path.normcase(pasta_arq) == os.path.normcase(pasta_ent)

    pasta_destino_csv = pasta_arq if em_entrada else pasta_ent
    if not em_entrada:
        try:
            os.makedirs(pasta_ent, exist_ok=True)
            sonda = os.path.join(pasta_ent, f".probe_{os.getpid()}")
            with open(sonda, "w") as _f:
                pass
            os.remove(sonda)
        except OSError:
            pasta_destino_csv = pasta_arq

    caminho_csv = os.path.join(pasta_destino_csv, f"{nome_base}.csv")

    caminho_gerado, qtd = converter_excel_para_csv(caminho, caminho_csv)
    log(f"  🔄 Excel → CSV: {os.path.basename(caminho)}  →  {os.path.basename(caminho_gerado)} ({qtd} linhas)")

    return caminho_gerado


def preparar_lista_arquivos(caminhos: list) -> tuple:
    """
    Recebe uma lista de caminhos selecionados (CSV e/ou Excel), converte os Excel
    para CSV no padrão ';' e devolve (lista_csvs_deduplicada, qtd_convertidos, lista_erros).
    """
    csvs = []
    vistos = set()
    convertidos = 0
    erros = []

    # Ordena priorizando arquivos Excel antes de CSVs homônimos para atualizar o CSV caso ambos sejam selecionados
    caminhos_ordenados = sorted(
        caminhos,
        key=lambda p: (0 if os.path.splitext(p)[1].lower() in EXTENSOES_EXCEL else 1, _natural_sort_key(p)),
    )

    for caminho in caminhos_ordenados:
        nome = os.path.basename(caminho)
        if _arquivo_temporario_ou_ignorado(nome):
            continue
        try:
            formato = _detectar_formato_arquivo(caminho)
            era_excel = (os.path.splitext(nome)[1].lower() in EXTENSOES_EXCEL) or (formato != "csv")
            caminho_csv = garantir_arquivo_csv(caminho)
            if era_excel:
                convertidos += 1
            chave = os.path.normcase(os.path.abspath(caminho_csv))
            if chave not in vistos:
                vistos.add(chave)
                csvs.append(caminho_csv)
        except Exception as ex:
            erros.append(f"{nome}: {ex}")
            log(f"❌ Falha ao preparar '{nome}': {ex}")

    csvs.sort(key=_natural_sort_key)
    return csvs, convertidos, erros


# ══════════════════════════════════════════════════════════════════
# FASE 1 — FORMATAÇÃO DO CSV
# ══════════════════════════════════════════════════════════════════
def formatar_csv(caminho_entrada: str, caminho_saida: str,
                 tip_transacao: str, tab_preco: str) -> int:
    """
    Transforma o CSV original exportado do banco no formato esperado pelo VOXIS:
      - Remove 1ª coluna (sequencial do DB, sem nome no header)
      - Resequencia NUM_LINHA_ARQUIVO (1, 2, 3…)
      - Substitui TIP_TRANSACAO e TAB_PRECO conforme parâmetros
    Retorna a quantidade de linhas de dados geradas.
    """
    conteudo = _ler_linhas_csv(caminho_entrada)

    if not conteudo:
        raise ValueError("Arquivo vazio")

    header_raw = conteudo[0].lstrip(";")
    colunas    = header_raw.split(";")

    for col in ("NUM_LINHA_ARQUIVO", "TIP_TRANSACAO", "TAB_PRECO"):
        if col not in colunas:
            raise ValueError(f"Coluna obrigatória '{col}' não encontrada")

    idx_num   = colunas.index("NUM_LINHA_ARQUIVO")
    idx_trans = colunas.index("TIP_TRANSACAO")
    idx_tab   = colunas.index("TAB_PRECO")

    linhas_saida = [header_raw]
    seq = 1

    for linha in conteudo[1:]:
        linha = linha.strip()
        if not linha:
            continue
        cols = linha.split(";")[1:]   # descarta 1ª coluna sequencial do DB
        while len(cols) < len(colunas):
            cols.append("")
        cols[idx_num]   = str(seq)
        cols[idx_trans] = tip_transacao
        cols[idx_tab]   = tab_preco
        linhas_saida.append(";".join(cols))
        seq += 1

    os.makedirs(os.path.dirname(caminho_saida), exist_ok=True)
    with open(caminho_saida, "w", encoding="utf-8", newline="") as f:
        f.write("\n".join(linhas_saida))

    return seq - 1


def formatar_csv_matr(caminho_entrada: str, pasta_saida_base: str) -> int:
    """
    Transforma o CSV original no formato MATR e divide em até 8 arquivos.
    """
    linhas = _ler_linhas_csv(caminho_entrada)

    if not linhas:
        raise ValueError("Arquivo vazio")

    colunas = linhas[0].split(";")
    if len(colunas) > 0:
        colunas = colunas[1:]  # remove primeira coluna

    idx_num = 1
    idx_cod_operadora = 2
    idx_tipo = 4
    idx_codigo = 6
    idx_dt_inicio = 8
    idx_dt_fim = 9
    idx_class = 11

    linhas_formatadas = []

    for linha in linhas[1:]:
        linha = linha.strip()
        if not linha:
            continue
            
        cols = linha.split(";")
        if len(cols) > 0:
            cols = cols[1:] # Remove primeira coluna
        
        while len(cols) < 30:
            cols.append("")
            
        cols[idx_cod_operadora] = cols[idx_cod_operadora].zfill(3)
        cols[idx_codigo] = cols[idx_codigo].zfill(8)
        cols[idx_dt_inicio] = cols[idx_dt_inicio].zfill(8)
        cols[idx_dt_fim] = cols[idx_dt_fim].zfill(8)
        
        linhas_formatadas.append(cols)

    os.makedirs(pasta_saida_base, exist_ok=True)
    nome_arq_base = os.path.splitext(os.path.basename(caminho_entrada))[0].replace("_original", "")
    linhas_totais = 0
    
    idx_pasta = 1
    for tipo in ('HP', 'SADT'):
        for classe in ('GERAL', 'LOCAL', 'FEDERATIVO', 'NACIONAL'):
            # Inicializa sem a linha do cabeçalho
            saida_final = []
            seq = 1
            
            for cols in linhas_formatadas:
                cols_copia = list(cols)
                cols_copia[idx_num] = str(seq)
                cols_copia[idx_tipo] = tipo
                # "GERAL" deve ser representado como em branco
                cols_copia[idx_class] = "" if classe == "GERAL" else classe
                
                saida_final.append(";".join(cols_copia))
                seq += 1
                
            subpasta = f"{idx_pasta:02d}_matr_{tipo.lower()}_{classe.lower()}"
            pasta_completa = os.path.join(pasta_saida_base, subpasta)
            os.makedirs(pasta_completa, exist_ok=True)
            
            dest = os.path.join(pasta_completa, f"{nome_arq_base}_MATR_{tipo}_{classe}.csv")
            with open(dest, "w", encoding="latin-1", newline="") as f:
                f.write("\n".join(saida_final))
            linhas_totais += (seq - 1)
            idx_pasta += 1

    return linhas_totais


def _preparar_selecao_em_thread() -> list:
    """Garante na thread de trabalho que todos os arquivos selecionados estejam em CSV."""
    global arquivos_selecionados
    prontos, _, erros = preparar_lista_arquivos(arquivos_selecionados)
    arquivos_selecionados = prontos
    if ui:
        ui.root.after(0, lambda n=len(prontos): ui.lbl_arq.config(text=f"{n} arquivo(s)"))
    if erros and not prontos:
        log("❌ Nenhum arquivo válido restou após a verificação CSV/Excel.")
    return prontos


def executar_formatacao():
    """Roda em thread separada. Formata todos os CSVs nas 4 variantes."""
    if not arquivos_selecionados:
        log("❌ Nenhum arquivo selecionado!")
        return
    if not pasta_saida:
        log("❌ Pasta de saída não definida!")
        return

    ui.root.after(0, ui.bloquear_botoes_fase1)

    arquivos_csv = _preparar_selecao_em_thread()
    if not arquivos_csv:
        ui.root.after(0, ui.liberar_botoes_fase1)
        return

    total_ok = total_err = 0
    log("═" * 48)
    log(f"🚀 Formatando {len(arquivos_csv)} arquivo(s) em 4 variantes...")

    for passo in PASSOS:
        pasta_passo = os.path.join(pasta_saida, passo["pasta"])
        os.makedirs(pasta_passo, exist_ok=True)
        log(f"\n📁 {passo['label']}")

        for arq in sorted(arquivos_csv, key=_natural_sort_key):
            nome = os.path.splitext(os.path.basename(arq))[0].replace("_original", "")
            dest = os.path.join(
                pasta_passo,
                f"{nome}_{passo['transacao']}_{passo['tab_preco'].replace('-','')}.csv")
            try:
                qtd = formatar_csv(arq, dest, passo["transacao"], passo["tab_preco"])
                log(f"  ✅ {nome}  →  {qtd} linhas")
                total_ok += 1
            except Exception as ex:
                log(f"  ❌ {nome}: {ex}")
                total_err += 1

    log("\n" + "═" * 48)
    log(f"✅ Formatação concluída!  {total_ok} gerado(s)."
        + (f"  ⚠️ {total_err} erro(s)." if total_err else ""))

    ui.root.after(0, ui.liberar_botoes_fase1)
    ui.root.after(0, ui.habilitar_automacao)


def executar_formatacao_matr():
    """Roda em thread separada. Formata CSVs usando lógica MATR."""
    if not arquivos_selecionados:
        log("❌ Nenhum arquivo selecionado!")
        return
    if not pasta_saida:
        log("❌ Pasta de saída não definida!")
        return

    ui.root.after(0, ui.bloquear_botoes_fase1)

    arquivos_csv = _preparar_selecao_em_thread()
    if not arquivos_csv:
        ui.root.after(0, ui.liberar_botoes_fase1)
        return

    total_ok = total_err = 0
    log("═" * 48)
    log(f"🚀 Formatando {len(arquivos_csv)} arquivo(s) em MATR (8 subpastas por arquivo)...")

    for arq in sorted(arquivos_csv, key=_natural_sort_key):
        try:
            qtd = formatar_csv_matr(arq, pasta_saida)
            log(f"  ✅ {os.path.basename(arq)}  →  {qtd} linhas totais (dividido)")
            total_ok += 1
        except Exception as ex:
            log(f"  ❌ {os.path.basename(arq)}: {ex}")
            total_err += 1

    log("\n" + "═" * 48)
    log(f"✅ Formatação MATR concluída!  {total_ok} processado(s)."
        + (f"  ⚠️ {total_err} erro(s)." if total_err else ""))

    ui.root.after(0, ui.liberar_botoes_fase1)
    ui.root.after(0, ui.habilitar_automacao)


def formatar_csv_cthb(caminho_entrada: str, pasta_saida_base: str) -> int:
    """
    Transforma o CSV original no formato CTHB e divide em HP e SADT.
    """
    linhas = _ler_linhas_csv(caminho_entrada)

    if not linhas:
        raise ValueError("Arquivo vazio")

    colunas = linhas[0].split(";")
    if len(colunas) > 0:
        colunas = colunas[1:]  # remove primeira coluna

    idx_num = 1
    idx_cod_operadora = 2
    idx_tipo = 4
    idx_dt_vigencia = 8

    linhas_formatadas = []

    for linha in linhas[1:]:
        linha = linha.strip()
        if not linha:
            continue
            
        cols = linha.split(";")
        if len(cols) > 0:
            cols = cols[1:] # Remove primeira coluna
        
        while len(cols) < 32:
            cols.append("")
            
        cols[idx_cod_operadora] = cols[idx_cod_operadora].zfill(3)
        cols[idx_dt_vigencia] = cols[idx_dt_vigencia].zfill(8)
        
        linhas_formatadas.append(cols)

    os.makedirs(pasta_saida_base, exist_ok=True)
    nome_arq_base = os.path.splitext(os.path.basename(caminho_entrada))[0].replace("_original", "")
    linhas_totais = 0
    
    idx_pasta = 1
    for tipo in ('HP', 'SADT'):
        saida_final = []
        seq = 1
        
        for cols in linhas_formatadas:
            cols_copia = list(cols)
            cols_copia[idx_num] = str(seq)
            cols_copia[idx_tipo] = tipo
            
            saida_final.append(";".join(cols_copia))
            seq += 1
            
        subpasta = f"{idx_pasta:02d}_cthb_{tipo.lower()}"
        pasta_completa = os.path.join(pasta_saida_base, subpasta)
        os.makedirs(pasta_completa, exist_ok=True)
        
        dest = os.path.join(pasta_completa, f"{nome_arq_base}_CTHB_{tipo}.csv")
        with open(dest, "w", encoding="latin-1", newline="") as f:
            f.write("\n".join(saida_final))
        linhas_totais += (seq - 1)
        idx_pasta += 1

    return linhas_totais


def executar_formatacao_cthb():
    """Roda em thread separada. Formata CSVs usando lógica CTHB."""
    if not arquivos_selecionados:
        log("❌ Nenhum arquivo selecionado!")
        return
    if not pasta_saida:
        log("❌ Pasta de saída não definida!")
        return

    ui.root.after(0, ui.bloquear_botoes_fase1)

    arquivos_csv = _preparar_selecao_em_thread()
    if not arquivos_csv:
        ui.root.after(0, ui.liberar_botoes_fase1)
        return

    total_ok = total_err = 0
    log("═" * 48)
    log(f"🚀 Formatando {len(arquivos_csv)} arquivo(s) em CTHB (2 subpastas por arquivo)...")

    for arq in sorted(arquivos_csv, key=_natural_sort_key):
        try:
            qtd = formatar_csv_cthb(arq, pasta_saida)
            log(f"  ✅ {os.path.basename(arq)}  →  {qtd} linhas totais (dividido)")
            total_ok += 1
        except Exception as ex:
            log(f"  ❌ {os.path.basename(arq)}: {ex}")
            total_err += 1

    log("\n" + "═" * 48)
    log(f"✅ Formatação CTHB concluída!  {total_ok} processado(s)."
        + (f"  ⚠️ {total_err} erro(s)." if total_err else ""))

    ui.root.after(0, ui.liberar_botoes_fase1)
    ui.root.after(0, ui.habilitar_automacao)

# ══════════════════════════════════════════════════════════════════
# FASE 2 — SELENIUM / AUTOMAÇÃO VOXIS
# ══════════════════════════════════════════════════════════════════

def _criar_driver() -> webdriver.Chrome:
    opts = webdriver.ChromeOptions()
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-notifications")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    opts.add_experimental_option("prefs", {
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
    })
    # Timeout do ChromeDriver elevado para suportar uploads de arquivos pesados.
    # keep_alive=True mantém a conexão HTTP aberta durante o processamento longo.
    timeout_proc = int(CONF.get("timeout_processamento", 120))
    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=opts,
    )
    driver.command_executor.set_timeout(timeout_proc + 60)
    return driver


def _switch_to_menu_frame(driver: webdriver.Chrome):
    """
    O SAUDI normalmente carrega o menu em um frame separado.
    Tenta encontrar o frame que contém o elemento de menu
    percorrendo todos os frames da página.
    """
    menu_id = CONF["menu_administracao_id"]
    driver.switch_to.default_content()

    # Tenta no conteúdo principal primeiro
    try:
        driver.find_element(By.ID, menu_id)
        return
    except NoSuchElementException:
        pass

    # Percorre <frame> e <iframe>
    for tag in ("frame", "iframe"):
        frames = driver.find_elements(By.TAG_NAME, tag)
        for frame in frames:
            try:
                driver.switch_to.frame(frame)
                driver.find_element(By.ID, menu_id)
                return   # achou — permanece nesse frame
            except (NoSuchElementException, WebDriverException):
                driver.switch_to.default_content()

    raise RuntimeError(
        "Frame do menu não encontrado. Verifique se o login foi bem-sucedido.")


def _fazer_login(driver: webdriver.Chrome, wait: WebDriverWait):
    log("🔑 Acessando VOXIS...")
    driver.get(CONF["url_sistema"])

    wait.until(EC.presence_of_element_located((By.NAME, "login")))

    campo_login = driver.find_element(By.NAME, "login")
    campo_senha = driver.find_element(By.NAME, "senha")
    campo_login.clear(); campo_login.send_keys(CONF["usuario"])
    campo_senha.clear(); campo_senha.send_keys(CONF["senha"])

    driver.find_element(By.ID, "btn_enviar").click()
    log("🔑 Login enviado — aguardando autenticação...")

    # Aguarda o menu aparecer como confirmação de login OK.
    # O SAUDI usa frameset, então o menu pode estar em um frame filho —
    # fazemos polling manual percorrendo todos os frames.
    menu_id  = CONF["menu_administracao_id"]
    deadline = time.time() + int(CONF.get("timeout_aguarde", 40))
    encontrado = False
    while time.time() < deadline and not encontrado:
        driver.switch_to.default_content()
        try:
            driver.find_element(By.ID, menu_id)
            encontrado = True
            break
        except NoSuchElementException:
            pass
        for tag in ("frame", "iframe"):
            for fr in driver.find_elements(By.TAG_NAME, tag):
                try:
                    driver.switch_to.frame(fr)
                    driver.find_element(By.ID, menu_id)
                    encontrado = True
                    break
                except (NoSuchElementException, WebDriverException):
                    driver.switch_to.default_content()
            if encontrado:
                break
        if not encontrado:
            time.sleep(0.8)
    if not encontrado:
        raise TimeoutException(
            f"Menu '{menu_id}' não encontrado após login — "
            "verifique credenciais ou ID do menu na config.")
    log("✅ Login realizado com sucesso!")


def _clicar_texto_em_qualquer_frame(driver: webdriver.Chrome,
                                    texto: str, timeout: int = 15):
    """
    Procura em todos os frames (até 2 níveis) um elemento com o texto exato
    e clica nele. Usa índices para evitar StaleElementReferenceException.
    Retorna o nome do frame onde achou.
    """
    xp = f"//*[normalize-space(text())='{texto}']"
    deadline = time.time() + timeout
    while time.time() < deadline:
        driver.switch_to.default_content()
        # contexto raiz
        try:
            el = driver.find_element(By.XPATH, xp)
            try: el.click()
            except Exception: driver.execute_script("arguments[0].click();", el)
            return "(raiz)"
        except NoSuchElementException:
            pass
        # nível 1
        for tag in ("frame", "iframe"):
            n1 = len(driver.find_elements(By.TAG_NAME, tag))
            for i in range(n1):
                try:
                    driver.switch_to.default_content()
                    frs1 = driver.find_elements(By.TAG_NAME, tag)
                    if i >= len(frs1):
                        break
                    fn1 = (frs1[i].get_attribute("name")
                           or frs1[i].get_attribute("id") or f"#{i}")
                    driver.switch_to.frame(i)
                    try:
                        el = driver.find_element(By.XPATH, xp)
                        tag = el.tag_name   # lê ANTES do clique
                        try: el.click()
                        except Exception:
                            driver.execute_script("arguments[0].click();", el)
                        return fn1
                    except NoSuchElementException:
                        pass
                    # nível 2
                    for tag2 in ("frame", "iframe"):
                        n2 = len(driver.find_elements(By.TAG_NAME, tag2))
                        for j in range(n2):
                            try:
                                driver.switch_to.default_content()
                                driver.switch_to.frame(i)
                                frs2 = driver.find_elements(By.TAG_NAME, tag2)
                                if j >= len(frs2):
                                    break
                                fn2 = (frs2[j].get_attribute("name")
                                       or frs2[j].get_attribute("id") or f"#{j}")
                                driver.switch_to.frame(j)
                                el = driver.find_element(By.XPATH, xp)
                                _ = el.tag_name   # valida antes do clique
                                try: el.click()
                                except Exception:
                                    driver.execute_script("arguments[0].click();", el)
                                return f"{fn1}>{fn2}"
                            except (NoSuchElementException, WebDriverException,
                                    StaleElementReferenceException):
                                pass
                except (WebDriverException, StaleElementReferenceException):
                    pass
        time.sleep(0.5)
    raise TimeoutException(f"Elemento com texto '{texto}' não encontrado")


def _encontrar_em_frame_conteudo(driver: webdriver.Chrome, wait: WebDriverWait,
                                 by, value):
    """
    Busca um elemento em frameConteudo e até 2 níveis de iframes aninhados.
    Deixa o driver posicionado no frame onde encontrou.
    """
    timeout = int(CONF.get("timeout_aguarde", 40))
    deadline = time.time() + timeout
    while time.time() < deadline:
        # Nível 0: frameConteudo direto
        try:
            driver.switch_to.default_content()
            driver.switch_to.frame(
                driver.find_element(By.NAME, CONF["frame_conteudo"]))
        except Exception:
            time.sleep(0.5)
            continue
        try:
            return driver.find_element(by, value)
        except NoSuchElementException:
            pass

        # Nível 1: iframes dentro de frameConteudo
        for tag in ("frame", "iframe"):
            n1 = len(driver.find_elements(By.TAG_NAME, tag))
            for i in range(n1):
                try:
                    driver.switch_to.default_content()
                    driver.switch_to.frame(
                        driver.find_element(By.NAME, CONF["frame_conteudo"]))
                    if i >= len(driver.find_elements(By.TAG_NAME, tag)):
                        break
                    driver.switch_to.frame(i)
                    try:
                        return driver.find_element(by, value)
                    except NoSuchElementException:
                        pass

                    # Nível 2: iframes dentro do iframe de nível 1
                    for tag2 in ("frame", "iframe"):
                        n2 = len(driver.find_elements(By.TAG_NAME, tag2))
                        for j in range(n2):
                            try:
                                driver.switch_to.default_content()
                                driver.switch_to.frame(
                                    driver.find_element(By.NAME, CONF["frame_conteudo"]))
                                if i >= len(driver.find_elements(By.TAG_NAME, tag)):
                                    break
                                driver.switch_to.frame(i)
                                if j >= len(driver.find_elements(By.TAG_NAME, tag2)):
                                    break
                                driver.switch_to.frame(j)
                                return driver.find_element(by, value)
                            except (NoSuchElementException, WebDriverException,
                                    StaleElementReferenceException):
                                pass
                except (WebDriverException, StaleElementReferenceException):
                    pass
        time.sleep(0.5)
    raise TimeoutException(f"Elemento ({by}='{value}') não encontrado em frameConteudo")


def _navegar_para_upload(driver: webdriver.Chrome, wait: WebDriverWait):
    """
    Menu: Administração → Integração → (Upload de Arquivos se existir).
    Em algumas versões do SAUDI, Integração já carrega o Integration Manager
    diretamente sem o link 'Upload de Arquivos'.
    """
    # 1) Clica em Administração (topFrame, <div>)
    _clicar_texto_em_qualquer_frame(driver, "Administração")
    log("  → Administração")

    # 2) Clica em Integração (frameConteudo, <a>)
    _clicar_texto_em_qualquer_frame(driver, "Integração")
    log("  → Integração")

    # 3) 'Upload de Arquivos' é opcional — sistema pode ir direto ao manager
    try:
        _clicar_texto_em_qualquer_frame(driver, "Upload de Arquivos",
                                        timeout=5)
        log("  → Upload de Arquivos")
    except Exception:
        log("  → Upload de Arquivos não encontrado — sistema foi direto ao manager")

    # 4) Aguarda o select de serviço (busca em nested frames)
    _encontrar_em_frame_conteudo(driver, wait, By.ID, "filtroServiceId")
    log("📂 Formulário de upload carregado")


def _selecionar_servico(driver: webdriver.Chrome, wait: WebDriverWait, servico: str):
    """
    Seleciona o serviço configurado via JS direto e aciona
    o formulário de upload usando submeter() + mostrarDivs(true).
    """
    # Garante que o driver está em frameConteudoExterno (nível 1 de aninhamento)
    _encontrar_em_frame_conteudo(driver, wait, By.ID, "filtroServiceId")

    # Re-entra limpo em frameConteudoExterno por índice para evitar stale refs
    driver.switch_to.default_content()
    driver.switch_to.frame(driver.find_element(By.NAME, CONF["frame_conteudo"]))
    driver.switch_to.frame(0)

    # 1) Define o valor e chama submeter() diretamente — não depende do onchange
    driver.execute_script("""
        var sel = document.getElementById('filtroServiceId');
        if (sel) sel.value = arguments[0];
        if (typeof submeter === 'function') {
            submeter('selecionarResumoServico');
        } else if (sel) {
            sel.dispatchEvent(new Event('change', {bubbles: true}));
        }
    """, servico)
    log(f"  ✅ Serviço {servico} selecionado (submeter chamado)")

    # 2) Aguarda formulário recarregar com os radio buttons (máx 15s)
    deadline = time.time() + 15
    while time.time() < deadline:
        try:
            driver.switch_to.default_content()
            driver.switch_to.frame(
                driver.find_element(By.NAME, CONF["frame_conteudo"]))
            driver.switch_to.frame(0)
            if driver.find_elements(By.NAME, "tipOperacao"):
                break
        except Exception:
            pass
        time.sleep(0.8)

    # 3) Seleciona 'NOVO ARQUIVO' e chama mostrarDivs(true) para revelar
    #    o sub-iframe com o campo de arquivo
    driver.switch_to.default_content()
    driver.switch_to.frame(driver.find_element(By.NAME, CONF["frame_conteudo"]))
    driver.switch_to.frame(0)
    driver.execute_script("""
        var radios = document.getElementsByName('tipOperacao');
        if (radios && radios.length > 0) radios[0].checked = true;
        if (typeof mostrarDivs === 'function') mostrarDivs(true);
    """)
    log("  ✅ Operação 'Novo Arquivo' selecionada")

    # 4) Aguarda o campo de arquivo aparecer (está em sub-frame#1 dentro de
    #    frameConteudoExterno — 3 níveis no total)
    _encontrar_em_frame_conteudo(driver, wait, By.CSS_SELECTOR, "input[type='file']")
    log("  ✅ Formulário pronto para upload")


def _fazer_upload(driver: webdriver.Chrome, wait: WebDriverWait,
                  caminho_arquivo: str):
    """Envia o caminho do arquivo para o input e clica em confirmar."""
    file_input = _encontrar_em_frame_conteudo(
        driver, wait, By.ID, "fileUpload_fileUploadVO_file")
    file_input.send_keys(os.path.abspath(caminho_arquivo))
    log(f"  📄 Arquivo: {os.path.basename(caminho_arquivo)}")

    btn = _encontrar_em_frame_conteudo(driver, wait, By.ID, "btConfirmar")
    btn.click()
    log("  ⏳ Processando...")


def _aguardar_processamento(driver: webdriver.Chrome, wait: WebDriverWait):
    """
    Aguarda o sistema processar o arquivo carregado.

    Estratégia em 3 camadas:
      1. Detecta redirecionamento de página (URL ou título muda)
      2. Detecta desaparecimento do botão Confirmar (formulário submetido)
      3. Fallback: aguarda timeout_processamento segundos (configurável no JSON)

    Configuração em voxis_config.json:
      "timeout_processamento": 180   ← segundos máximos de espera (padrão: 120)
    """
    timeout_proc = int(CONF.get("timeout_processamento", 120))
    log(f"  ⏳ Aguardando processamento (máx {timeout_proc}s)...")

    url_antes    = driver.current_url
    titulo_antes = driver.title
    deadline     = time.time() + timeout_proc

    while time.time() < deadline:
        try:
            # Camada 1: URL ou título mudou → sistema redirecionou após processar
            if driver.current_url != url_antes or driver.title != titulo_antes:
                time.sleep(1)   # estabiliza a página nova
                log("  ✅ Processamento concluído (redirecionamento detectado)")
                return

            # Camada 2: botão Confirmar sumiu → formulário foi processado
            try:
                driver.switch_to.default_content()
                driver.switch_to.frame(
                    driver.find_element(By.NAME, CONF["frame_conteudo"]))
                driver.switch_to.frame(0)
            except Exception:
                pass
            btns = driver.find_elements(By.ID, "btConfirmar")
            if not btns or not btns[0].is_displayed():
                time.sleep(2)   # aguarda página estabilizar
                log("  ✅ Processamento concluído (botão removido da tela)")
                return

        except WebDriverException:
            # Driver em transição de página — sinal de que o upload foi aceito
            time.sleep(1)
            log("  ✅ Processamento concluído (navegação detectada)")
            return

        time.sleep(1)

    # Fallback: timeout esgotado, continua mesmo assim com aviso
    log(f"  ⚠️ Timeout de {timeout_proc}s atingido — continuando para o próximo arquivo")


# ── Loop principal ─────────────────────────────────────────────────
def executar_automacao(modo="NORMAL"):
    """Roda em thread separada. Percorre os passos × N arquivos."""
    global _driver, _automation_on, _stop_flag, ponto_retomada

    _automation_on = True
    _stop_flag     = False
    _pause_event.set()

    total_ok = total_err = 0
    pular_ate_encontrar = bool(ponto_retomada)

    try:
        _driver = _criar_driver()
        wait    = WebDriverWait(_driver, int(CONF.get("timeout_aguarde", 40)))

        _fazer_login(_driver, wait)
        
        modo_servico = modo if modo in ("MATR", "CTHB") else CONF["servico"]

        for passo in PASSOS:
            if _stop_flag:
                break

            pasta_passo = os.path.join(pasta_saida, passo["pasta"])
            if not os.path.isdir(pasta_passo):
                log(f"⚠️  Pasta não encontrada: {passo['pasta']} — pulando")
                continue

            arquivos_passo = sorted([
                os.path.join(pasta_passo, f)
                for f in os.listdir(pasta_passo)
                if f.lower().endswith(".csv")
            ], key=_natural_sort_key)

            if not arquivos_passo:
                log(f"⚠️  Nenhum CSV em {passo['pasta']} — pulando")
                continue

            log(f"\n{'═' * 48}")
            log(f"📋 {passo['label']}  ({len(arquivos_passo)} arquivo(s))")
            ui.root.after(0, lambda p=passo["id"]: ui.marcar_passo_ativo(p))

            for idx, arq in enumerate(arquivos_passo, 1):
                if _stop_flag:
                    break

                _pause_event.wait()   # trava aqui se estiver pausado
                if _stop_flag:
                    break

                nome = os.path.basename(arq)
                
                # Lógica de Retomada
                if pular_ate_encontrar:
                    if passo["id"] == ponto_retomada[0] and nome == ponto_retomada[1]:
                        pular_ate_encontrar = False
                        ponto_retomada = None  # Limpa global
                    else:
                        log(f"  ⏭ Pulando: {nome}")
                        continue
                        
                log(f"\n  [{idx}/{len(arquivos_passo)}] {nome}")
                ui.root.after(0, lambda n=nome, i=idx, t=len(arquivos_passo):
                              ui.status(arquivo=n, progresso=f"{i}/{t}"))

                try:
                    _navegar_para_upload(_driver, wait)
                    _selecionar_servico(_driver, wait, modo_servico)
                    _fazer_upload(_driver, wait, arq)
                    _aguardar_processamento(_driver, wait)
                    log(f"  ✅ OK")
                    total_ok += 1
                except TimeoutException:
                    log(f"  ❌ Timeout — {nome}")
                    total_err += 1
                except Exception as ex:
                    log(f"  ❌ Erro: {ex}")
                    total_err += 1

            if not _stop_flag:
                ui.root.after(0, lambda p=passo["id"]: ui.marcar_passo_concluido(p))
                log(f"\n✅ {passo['label']} finalizado!")

        if _stop_flag:
            log("\n🛑 Automação interrompida pelo usuário.")
        else:
            log(f"\n{'═' * 48}")
            log(f"🎉 Automação concluída!  ✅ {total_ok} OK"
                + (f"  ❌ {total_err} erro(s)" if total_err else ""))

    except Exception as ex:
        log(f"\n❌ [ERRO CRÍTICO] {ex}")
    finally:
        if _driver:
            try:
                _driver.quit()
            except Exception:
                pass
            _driver = None
        _automation_on = False
        ui.root.after(0, ui.finalizar_automacao)


# ══════════════════════════════════════════════════════════════════
# UI  (Tkinter — tema escuro, arrastável, sempre no topo)
# ══════════════════════════════════════════════════════════════════
class AutoVoxisUI:
    C = {
        "bg":       "#1e1e2e",
        "card":     "#2a2a3e",
        "card2":    "#313145",
        "bar":      "#11111b",
        "texto":    "#cdd6f4",
        "dim":      "#585b70",
        "azul":     "#89b4fa",
        "ciano":    "#89dceb",
        "verde":    "#a6e3a1",
        "vermelho": "#f38ba8",
        "amarelo":  "#f9e2af",
        "laranja":  "#fab387",
    }

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Auto VOXIS")
        self.root.attributes("-topmost", True)
        self.root.attributes("-alpha", 0.96)
        self.root.overrideredirect(True)
        self.root.configure(bg=self.C["bg"])

        w, h = 420, 700
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        self.root.geometry(f"{w}x{h}+{sw - w - 20}+{sh - h - 60}")
        self.root.resizable(False, False)

        self._dx = self._dy = 0
        self._minimizado    = False
        self._altura_normal = h
        self._btn_passo     = {}
        self._lbl_passo     = {}

        self._build()
        self.root.after(200, self._init_saida_padrao)
        self.root.after(100, self._poll)

    # ────────────────────────────── BUILD
    def _build(self):
        C = self.C

        # ── Barra de título ─────────────────────────────────────
        bar = tk.Frame(self.root, bg=C["bar"], height=36)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        tk.Label(bar, text="🏥  AUTO VOXIS", fg=C["azul"], bg=C["bar"],
                 font=("Segoe UI", 10, "bold")).pack(side="left", padx=12)
        tk.Button(bar, text="✕", fg=C["vermelho"], bg=C["bar"], bd=0,
                  font=("Segoe UI", 11, "bold"), cursor="hand2",
                  activebackground=C["bar"], activeforeground=C["vermelho"],
                  command=self.root.destroy).pack(side="right", padx=8)
        self.btn_min = tk.Button(
            bar, text="─", fg=C["dim"], bg=C["bar"], bd=0,
            font=("Segoe UI", 11, "bold"), cursor="hand2",
            activebackground=C["bar"], activeforeground=C["texto"],
            command=self._toggle_minimizar)
        self.btn_min.pack(side="right", padx=2)
        for w in (bar, *bar.winfo_children()):
            w.bind("<ButtonPress-1>", self._drag_start)
            w.bind("<B1-Motion>",     self._drag_move)

        # ── Corpo ────────────────────────────────────────────────
        self._corpo = tk.Frame(self.root, bg=C["bg"])
        self._corpo.pack(fill="both", expand=True)

        # ── Card de status ───────────────────────────────────────
        card = tk.Frame(self._corpo, bg=C["card"], padx=10, pady=8)
        card.pack(fill="x", padx=8, pady=(6, 0))
        self.lbl_arq     = self._row(card, "ARQUIVOS",  "0 selecionado(s)")
        self.lbl_saida   = self._row(card, "SAÍDA",     "—")
        self.lbl_arquivo = self._row(card, "ENVIANDO",  "—")
        self.lbl_prog    = self._row(card, "PROGRESSO", "—")

        # ── Card de passos ───────────────────────────────────────
        self.pcard = tk.Frame(self._corpo, bg=C["card"], padx=10, pady=8)
        self.pcard.pack(fill="x", padx=8, pady=(6, 0))
        tk.Label(self.pcard, text="PASSOS DE CARGA NO VOXIS", fg=C["dim"],
                 bg=C["card"], font=("Segoe UI", 7, "bold")).pack(
                     anchor="w", pady=(0, 4))

        self.passos_container = tk.Frame(self.pcard, bg=C["card"])
        self.passos_container.pack(fill="x")
        self._build_passos_ui("NORMAL")

        # ── Fase 1 — Formatação ──────────────────────────────────
        tk.Frame(self._corpo, bg=C["dim"], height=1).pack(
            fill="x", padx=8, pady=(8, 0))
            
        self.modo_fluxo = tk.StringVar(value="NORMAL")
        fr_modos = tk.Frame(self._corpo, bg=C["bg"])
        fr_modos.pack(fill="x", padx=12, pady=(3, 0))
        tk.Radiobutton(fr_modos, text="Fluxo Padrão (CMAT)", variable=self.modo_fluxo, value="NORMAL", bg=C["bg"], fg=C["texto"], selectcolor=C["card"], activebackground=C["bg"], activeforeground=C["azul"], command=self._on_modo_change).pack(side="left")
        tk.Radiobutton(fr_modos, text="Fluxo MATR", variable=self.modo_fluxo, value="MATR", bg=C["bg"], fg=C["texto"], selectcolor=C["card"], activebackground=C["bg"], activeforeground=C["azul"], command=self._on_modo_change).pack(side="left", padx=10)
        tk.Radiobutton(fr_modos, text="Fluxo CTHB", variable=self.modo_fluxo, value="CTHB", bg=C["bg"], fg=C["texto"], selectcolor=C["card"], activebackground=C["bg"], activeforeground=C["azul"], command=self._on_modo_change).pack(side="left")

        tk.Label(self._corpo, text="FASE 1 · FORMATAÇÃO", fg=C["dim"],
                 bg=C["bg"], font=("Segoe UI", 7, "bold")).pack(
                     anchor="w", padx=12, pady=(3, 0))
        self.bf1 = tk.Frame(self._corpo, bg=C["bg"])
        self.bf1.pack(fill="x", padx=8, pady=(2, 0))
        self.btn_arqs  = self._btn(self.bf1, "📄 Arquivos", "#1e66f5", self._sel_arquivos)
        self.btn_pasta = self._btn(self.bf1, "📁 Saída",    "#7287fd", self._sel_pasta)
        self.btn_fmt   = self._btn(self.bf1, "⚙️ Formatar", "#40a02b", self._formatar)
        self.btn_limpa = self._btn(self.bf1, "🗑 Limpar",   "#585b70", self._limpar)

        # ── Fase 2 — Automação ───────────────────────────────────
        tk.Frame(self._corpo, bg=C["dim"], height=1).pack(
            fill="x", padx=8, pady=(6, 0))
        tk.Label(self._corpo, text="FASE 2 · AUTOMAÇÃO VOXIS", fg=C["dim"],
                 bg=C["bg"], font=("Segoe UI", 7, "bold")).pack(
                     anchor="w", padx=12, pady=(3, 0))
        self.bf2 = tk.Frame(self._corpo, bg=C["bg"])
        self.bf2.pack(fill="x", padx=8, pady=(2, 4))
        self.btn_auto  = self._btn(self.bf2, "▶ Iniciar Automação", "#1e66f5",
                                   self._iniciar_automacao, state="disabled")
        self.btn_retomar = self._btn(self.bf2, "▶ Retomar De...", "#8839ef",
                                     self._abrir_janela_retomar)
        self.btn_pausa = self._btn(self.bf2, "⏸ Pausar", "#df8e1d",
                                   self._toggle_pausa, state="disabled")
        self.btn_parar = self._btn(self.bf2, "🛑 Parar",  "#d20f39",
                                   self._parar, state="disabled")

        # ── Log ──────────────────────────────────────────────────
        lf = tk.Frame(self._corpo, bg=C["bg"])
        lf.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        tk.Label(lf, text="LOG", fg=C["dim"], bg=C["bg"],
                 font=("Segoe UI", 7, "bold")).pack(anchor="w")
        borda = tk.Frame(lf, bg=C["dim"], padx=1, pady=1)
        borda.pack(fill="both", expand=True)
        self.txt = tk.Text(borda, bg=C["bar"], fg=C["texto"],
                           font=("Consolas", 8), wrap="word", bd=0,
                           state="disabled", spacing1=2,
                           selectbackground=C["card"])
        sb = tk.Scrollbar(borda, command=self.txt.yview, bg=C["card"],
                          width=8, troughcolor=C["bg"])
        self.txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt.pack(fill="both", expand=True)
        self.txt.tag_configure("ok",    foreground=C["verde"])
        self.txt.tag_configure("erro",  foreground=C["vermelho"])
        self.txt.tag_configure("aviso", foreground=C["amarelo"])
        self.txt.tag_configure("info",  foreground=C["ciano"])
        self.txt.tag_configure("dim",   foreground=C["dim"])
        self.txt.tag_configure("hora",  foreground=C["dim"])

    def _build_passos_ui(self, modo):
        global PASSOS
        for widget in self.passos_container.winfo_children():
            widget.destroy()
        
        self._lbl_passo.clear()
        self._btn_passo.clear()

        if modo == "MATR":
            PASSOS = []
            idx = 1
            for tipo in ('HP', 'SADT'):
                for classe in ('GERAL', 'LOCAL', 'FEDERATIVO', 'NACIONAL'):
                    pasta = f"{idx:02d}_matr_{tipo.lower()}_{classe.lower()}"
                    PASSOS.append({
                        "id": idx,
                        "transacao": "MATR",
                        "tab_preco": "MATR",
                        "pasta": pasta,
                        "label": f"{idx} · UPLOAD MATR {tipo} {classe}",
                    })
                    idx += 1
        elif modo == "CTHB":
            PASSOS = []
            idx = 1
            for tipo in ('HP', 'SADT'):
                pasta = f"{idx:02d}_cthb_{tipo.lower()}"
                PASSOS.append({
                    "id": idx,
                    "transacao": "CTHB",
                    "tab_preco": "CTHB",
                    "pasta": pasta,
                    "label": f"{idx} · UPLOAD CTHB {tipo}",
                })
                idx += 1
        else:
            PASSOS = _gerar_passos(CONF.get("tabelas_preco", []))

        C = self.C
        for p in PASSOS:
            frame = tk.Frame(self.passos_container, bg=C["card2"], padx=6, pady=4)
            frame.pack(fill="x", pady=2)
            lbl_ind = tk.Label(frame, text="○", fg=C["dim"], bg=C["card2"],
                               font=("Segoe UI", 9, "bold"), width=2)
            lbl_ind.pack(side="left")
            self._lbl_passo[p["id"]] = lbl_ind
            tk.Label(frame, text=p["label"], fg=C["dim"], bg=C["card2"],
                     font=("Segoe UI", 8), anchor="w").pack(
                         side="left", fill="x", expand=True, padx=(4, 0))
            btn = tk.Button(
                frame, text="📂", fg=C["dim"], bg=C["card2"], bd=0, padx=4,
                font=("Segoe UI", 9), cursor="hand2",
                activebackground=C["card2"], activeforeground=C["azul"],
                state="disabled",
                command=lambda pid=p["id"]: self._abrir_pasta_passo(pid))
            btn.pack(side="right")
            self._btn_passo[p["id"]] = btn

    def _on_modo_change(self):
        modo = self.modo_fluxo.get()
        self._build_passos_ui(modo)

    # ────────────────────────────── HELPERS
    def _row(self, parent, label, valor="—"):
        C = self.C
        f = tk.Frame(parent, bg=C["card"])
        f.pack(fill="x", pady=1)
        tk.Label(f, text=f"{label}:", fg=C["dim"], bg=C["card"],
                 font=("Segoe UI", 7, "bold"), width=11, anchor="w").pack(side="left")
        lbl = tk.Label(f, text=valor, fg=C["texto"], bg=C["card"],
                       font=("Segoe UI", 8), anchor="w")
        lbl.pack(side="left", fill="x", expand=True)
        return lbl

    def _btn(self, parent, txt, cor, cmd, state="normal"):
        b = tk.Button(parent, text=txt, bg=cor, fg="white", bd=0, relief="flat",
                      font=("Segoe UI", 8, "bold"), cursor="hand2", command=cmd,
                      padx=6, pady=5, activebackground=cor, activeforeground="white",
                      state=state)
        b.pack(side="left", expand=True, fill="x", padx=2)
        return b

    def _init_saida_padrao(self):
        trunc = pasta_saida if len(pasta_saida) <= 38 else "…" + pasta_saida[-35:]
        self.lbl_saida.config(text=trunc)

    # ────────────────────────────── ARRASTAR
    def _drag_start(self, e):
        self._dx = e.x_root - self.root.winfo_x()
        self._dy = e.y_root - self.root.winfo_y()

    def _drag_move(self, e):
        self.root.geometry(f"+{e.x_root - self._dx}+{e.y_root - self._dy}")

    def _toggle_minimizar(self):
        if self._minimizado:
            self._corpo.pack(fill="both", expand=True)
            geo = self.root.geometry()
            x, y = geo.split("+")[1], geo.split("+")[2]
            self.root.geometry(f"420x{self._altura_normal}+{x}+{y}")
            self.btn_min.config(text="─")
            self._minimizado = False
        else:
            self._altura_normal = self.root.winfo_height()
            self._corpo.pack_forget()
            geo = self.root.geometry()
            x, y = geo.split("+")[1], geo.split("+")[2]
            self.root.geometry(f"420x36+{x}+{y}")
            self.btn_min.config(text="□")
            self._minimizado = True

    # ────────────────────────────── FASE 1
    def _sel_arquivos(self):
        global arquivos_selecionados
        inicial = DIR_ENTRADA if os.path.isdir(DIR_ENTRADA) else _BASE_DIR
        arqs = filedialog.askopenfilenames(
            title="Selecionar arquivos originais (CSV ou Excel)",
            initialdir=inicial,
            filetypes=[
                ("CSV e Excel", "*.csv *.xlsx *.xls *.xlsm"),
                ("CSV", "*.csv"),
                ("Excel", "*.xlsx *.xls *.xlsm"),
                ("Todos", "*.*"),
            ])
        if not arqs:
            return

        # Filtra eventuais arquivos temporários (~$) caso selecionados com Ctrl+A
        arqs_validos = [
            a for a in arqs
            if not _arquivo_temporario_ou_ignorado(os.path.basename(a))
        ]
        if not arqs_validos:
            return

        precisa_converter = any(
            os.path.splitext(a)[1].lower() in EXTENSOES_EXCEL for a in arqs_validos
        )
        if not precisa_converter:
            # Verifica rapidamente magic bytes caso haja Excel renomeado para .csv
            for a in arqs_validos:
                try:
                    if _detectar_formato_arquivo(a) != "csv":
                        precisa_converter = True
                        break
                except Exception:
                    precisa_converter = True
                    break

        if not precisa_converter:
            arquivos_selecionados = sorted(arqs_validos, key=_natural_sort_key)
            n = len(arquivos_selecionados)
            self.lbl_arq.config(text=f"{n} arquivo(s)")
            log(f"📄 {n} arquivo(s) CSV selecionado(s)")
            for a in arquivos_selecionados:
                log(f"   • {os.path.basename(a)}")
            return

        # Converte somente os arquivos selecionados que forem Excel, em thread separada
        self.bloquear_botoes_fase1()
        log(f"⏳ Verificando seleção e convertendo Excel para CSV ({len(arqs_validos)} item(ns))...")

        def _worker_sel():
            global arquivos_selecionados
            try:
                prontos, qtd_conv, erros = preparar_lista_arquivos(arqs_validos)
                arquivos_selecionados = prontos
                n = len(prontos)
                self.root.after(0, lambda: self.lbl_arq.config(text=f"{n} arquivo(s)"))
                log(
                    f"📄 {n} arquivo(s) pronto(s) em CSV"
                    + (f" ({qtd_conv} convertido(s) de Excel)" if qtd_conv else "")
                )
                for a in prontos:
                    log(f"   • {os.path.basename(a)}")
                if erros:
                    self.root.after(
                        0,
                        lambda: messagebox.showwarning(
                            "Aviso na conversão",
                            "Alguns arquivos apresentaram erro na conversão:\n\n"
                            + "\n".join(erros[:8]),
                        ),
                    )
            finally:
                self.root.after(0, self.liberar_botoes_fase1)

        threading.Thread(target=_worker_sel, daemon=True).start()

    def _sel_pasta(self):
        global pasta_saida
        inicial = DIR_SAIDA if os.path.isdir(DIR_SAIDA) else _BASE_DIR
        pasta = filedialog.askdirectory(title="Pasta de saída", initialdir=inicial)
        if pasta:
            pasta_saida = pasta
            trunc = pasta if len(pasta) <= 38 else "…" + pasta[-35:]
            self.lbl_saida.config(text=trunc)
            log(f"📁 Saída: {pasta}")

    def _formatar(self):
        if not arquivos_selecionados:
            messagebox.showerror("Erro", "Selecione os arquivos originais primeiro.")
            return
        modo = self.modo_fluxo.get()
        if modo == "MATR":
            threading.Thread(target=executar_formatacao_matr, daemon=True).start()
        elif modo == "CTHB":
            threading.Thread(target=executar_formatacao_cthb, daemon=True).start()
        else:
            threading.Thread(target=executar_formatacao, daemon=True).start()

    def _apagar_conteudo_dir(self, pasta: str) -> tuple:
        """
        Apaga todos os arquivos e subpastas dentro da pasta (mantém a pasta raiz).
        Retorna (qtd_apagados, lista_tuplas_erro[(caminho, excecao)]).
        """
        apagados = 0
        erros = []
        if not pasta or not os.path.isdir(pasta):
            return 0, []

        gc.collect()  # garante liberação imediata de eventuais descritores em memória

        for root, dirs, files in os.walk(pasta, topdown=False):
            for nome in files:
                caminho = os.path.join(root, nome)
                removido = False
                ultimo_erro = None
                for tentativa in range(3):
                    try:
                        try:
                            os.chmod(caminho, stat.S_IWRITE)
                        except OSError:
                            pass
                        os.remove(caminho)
                        apagados += 1
                        removido = True
                        break
                    except FileNotFoundError:
                        # Ex: arquivo ~$ temporário removido automaticamente ao fechar o Excel
                        removido = True
                        break
                    except Exception as ex:
                        ultimo_erro = ex
                        time.sleep(0.08)
                if not removido and ultimo_erro is not None:
                    erros.append((caminho, ultimo_erro))

            for nome in dirs:
                caminho = os.path.join(root, nome)
                try:
                    os.chmod(caminho, stat.S_IWRITE)
                except OSError:
                    pass
                try:
                    os.rmdir(caminho)
                except Exception:
                    pass
        return apagados, erros

    def _limpar(self):
        global arquivos_selecionados
        global pasta_saida

        msg = (
            "Isso vai apagar TODOS os arquivos em:\n"
            f"- Entrada: {DIR_ENTRADA}\n"
            f"- Saída:   {pasta_saida}\n\n"
            "Deseja continuar?"
        )
        if not messagebox.askyesno("Confirmar limpeza", msg):
            return

        total_apag_ent = 0
        total_apag_sai = 0

        while True:
            apag_ent, err_ent = self._apagar_conteudo_dir(DIR_ENTRADA)
            apag_sai, err_sai = self._apagar_conteudo_dir(pasta_saida)
            total_apag_ent += apag_ent
            total_apag_sai += apag_sai

            erros_todos = err_ent + err_sai
            if not erros_todos:
                break

            # Destaca arquivos abertos no Excel (WinError 32 / PermissionError), omitindo ~$ duplicados na listagem
            nomes_travados = []
            for cam, _ex in erros_todos:
                base = os.path.basename(cam)
                if not base.startswith("~$"):
                    nomes_travados.append(base)
            if not nomes_travados:
                nomes_travados = [os.path.basename(cam) for cam, _ in erros_todos]

            lista_txt = "\n".join(f"• {n}" for n in nomes_travados[:8])
            repetir = messagebox.askretrycancel(
                "Arquivo em uso (ex: Excel aberto)",
                "Não foi possível apagar o(s) seguinte(s) arquivo(s) porque estão "
                "abertos em outro programa (como o Microsoft Excel):\n\n"
                f"{lista_txt}\n\n"
                "Feche o(s) arquivo(s) no Excel e clique em 'Repetir' para concluir a limpeza."
            )
            if not repetir:
                break

        arquivos_selecionados = []
        self.lbl_arq.config(text="0 selecionado(s)")
        self.lbl_arquivo.config(text="—")
        self.lbl_prog.config(text="—")
        for pid in self._lbl_passo:
            self._lbl_passo[pid].config(text="○", fg=self.C["dim"])
            self._btn_passo[pid].config(state="disabled", fg=self.C["dim"])
        self.btn_auto.config(state="disabled")
        self._limpar_log()
        log(f"🗑  Limpo. Entrada: {total_apag_ent} arquivo(s). Saída: {total_apag_sai} arquivo(s).")

        if erros_todos:
            log("⚠️  Alguns arquivos permaneceram por estarem abertos em outro programa:")
            for cam, ex in erros_todos[:10]:
                log(f"   • {os.path.basename(cam)}: {ex}")

    def _limpar_log(self):
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.config(state="disabled")

    # ────────────────────────────── FASE 2
    def _iniciar_automacao(self):
        if not CONF.get("usuario") or not CONF.get("senha"):
            messagebox.showerror(
                "Configuração incompleta",
                f"Preencha usuário e senha em:\n{ARQUIVO_CONF}")
            return
        self.btn_auto.config(state="disabled")
        self.btn_retomar.config(state="disabled")
        self.btn_pausa.config(state="normal")
        self.btn_parar.config(state="normal")
        for b in (self.btn_arqs, self.btn_pasta, self.btn_fmt, self.btn_limpa):
            b.config(state="disabled")
        modo = self.modo_fluxo.get()
        threading.Thread(target=executar_automacao, args=(modo,), daemon=True).start()

    def _toggle_pausa(self):
        C = self.C
        if _pause_event.is_set():
            _pause_event.clear()
            self.btn_pausa.config(text="▶ Retomar", bg="#40a02b")
            log("⏸ Automação pausada.")
            log("   💡 Você pode editar o voxis_config.json agora — será relido ao retomar.")
        else:
            # Recarrega o JSON para pegar alterações feitas durante a pausa
            global CONF
            try:
                CONF = _carregar_config()
                log("🔄 Configuração recarregada do voxis_config.json")
            except Exception as ex:
                log(f"⚠️ Erro ao recarregar config: {ex} — mantendo configuração anterior")
            _pause_event.set()
            self.btn_pausa.config(text="⏸ Pausar", bg="#df8e1d")
            log("▶ Automação retomada.")

    def _parar(self):
        global _stop_flag
        _stop_flag = True
        _pause_event.set()   # desbloqueia se estiver pausado
        self.btn_parar.config(state="disabled")
        log("🛑 Sinal de parada enviado — aguardando arquivo atual terminar...")

    def _abrir_pasta_passo(self, passo_id: int):
        passo = next((p for p in PASSOS if p["id"] == passo_id), None)
        if not passo:
            return
        caminho = os.path.join(pasta_saida, passo["pasta"])
        if os.path.isdir(caminho):
            subprocess.Popen(f'explorer "{caminho}"')
        else:
            messagebox.showwarning("Aviso", f"Pasta não encontrada:\n{caminho}")

    def _abrir_janela_retomar(self):
        itens = []
        for p in PASSOS:
            caminho_passo = os.path.join(pasta_saida, p["pasta"])
            if os.path.isdir(caminho_passo):
                arquivos = sorted([
                    f for f in os.listdir(caminho_passo)
                    if f.lower().endswith(".csv")
                ], key=_natural_sort_key)
                for a in arquivos:
                    itens.append({
                        "passo_id": p["id"],
                        "arquivo": a,
                        "display": f"[{p['id']:02d}] {a}"
                    })
                    
        if not itens:
            messagebox.showinfo("Aviso", "Nenhum arquivo encontrado na pasta de saída.")
            return

        top = tk.Toplevel(self.root)
        top.title("Retomar")
        top.geometry("450x500")
        x = self.root.winfo_x()
        y = self.root.winfo_y()
        top.geometry(f"+{x - 15}+{y - 50}")
        top.attributes("-topmost", True)
        top.configure(bg=self.C["bg"])
        
        tk.Label(top, text="Selecione de onde a automação deve continuar:",
                 bg=self.C["bg"], fg=self.C["texto"], font=("Segoe UI", 10, "bold")).pack(pady=(15, 5))
                 
        frame_list = tk.Frame(top, bg=self.C["bg"])
        frame_list.pack(fill="both", expand=True, padx=15, pady=5)

        lb = tk.Listbox(frame_list, bg=self.C["card"], fg=self.C["texto"],
                        selectbackground=self.C["azul"], selectforeground="white",
                        font=("Segoe UI", 9), highlightthickness=0, bd=0)
        sb = tk.Scrollbar(frame_list, command=lb.yview, bg=self.C["card"], width=12)
        lb.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        lb.pack(side="left", fill="both", expand=True)
        
        for item in itens:
            lb.insert("end", "  " + item["display"])
            
        def confirmar():
            sel = lb.curselection()
            if not sel:
                messagebox.showwarning("Aviso", "Selecione um arquivo primeiro.")
                return
            escolha = itens[sel[0]]
            global ponto_retomada
            ponto_retomada = (escolha["passo_id"], escolha["arquivo"])
            top.destroy()
            log(f"🚀 Retomada a partir de: {escolha['arquivo']}")
            self._iniciar_automacao()
            
        btn_frame = tk.Frame(top, bg=self.C["bg"])
        btn_frame.pack(fill="x", pady=15, padx=15)
        
        tk.Button(btn_frame, text="Cancelar", bg=self.C["dim"], fg="white", bd=0,
                  font=("Segoe UI", 9, "bold"), cursor="hand2", command=top.destroy,
                  padx=15, pady=6).pack(side="left", expand=True, fill="x", padx=2)
                  
        tk.Button(btn_frame, text="Confirmar e Iniciar", bg=self.C["verde"], fg="white", bd=0,
                  font=("Segoe UI", 9, "bold"), cursor="hand2", command=confirmar,
                  padx=15, pady=6).pack(side="left", expand=True, fill="x", padx=2)

    # ────────────────────────────── ESTADOS DOS PASSOS (chamados da thread)
    def marcar_passo_ativo(self, passo_id: int):
        self._lbl_passo[passo_id].config(text="►", fg=self.C["amarelo"])
        self._btn_passo[passo_id].config(state="normal", fg=self.C["azul"])

    def marcar_passo_concluido(self, passo_id: int):
        self._lbl_passo[passo_id].config(text="✓", fg=self.C["verde"])
        self._btn_passo[passo_id].config(fg=self.C["verde"])

    def habilitar_automacao(self):
        """Chamado ao fim da formatação."""
        self.btn_auto.config(state="normal")
        self.btn_retomar.config(state="normal")
        for pid in self._btn_passo:
            self._btn_passo[pid].config(state="normal", fg=self.C["ciano"])

    def finalizar_automacao(self):
        """Chamado ao fim (ou erro) da automação."""
        C = self.C
        self.btn_pausa.config(state="disabled", text="⏸ Pausar", bg="#df8e1d")
        self.btn_parar.config(state="disabled")
        self.btn_auto.config(state="normal")
        self.btn_retomar.config(state="normal")
        for b in (self.btn_arqs, self.btn_pasta, self.btn_fmt, self.btn_limpa):
            b.config(state="normal")

    def status(self, arquivo: str = None, progresso: str = None):
        """Atualiza labels de status (thread-safe via root.after)."""
        def _do():
            _t = lambda s, n: (s[:n - 1] + "…") if len(s) > n else s
            if arquivo   is not None: self.lbl_arquivo.config(text=_t(arquivo, 42))
            if progresso is not None: self.lbl_prog.config(text=progresso)
        self.root.after(0, _do)

    def bloquear_botoes_fase1(self):
        for b in (self.btn_arqs, self.btn_pasta, self.btn_fmt, self.btn_limpa):
            b.config(state="disabled")

    def liberar_botoes_fase1(self):
        for b in (self.btn_arqs, self.btn_pasta, self.btn_fmt, self.btn_limpa):
            b.config(state="normal")

    # ────────────────────────────── POLL DO LOG
    def _poll(self):
        try:
            while True:
                mensagem, nivel = log_queue.get_nowait()
                self._append_log(mensagem, nivel)
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _append_log(self, mensagem: str, nivel: str):
        hora = datetime.now().strftime("%H:%M:%S")
        self.txt.config(state="normal")
        self.txt.insert("end", f"[{hora}] ", "hora")
        self.txt.insert("end", mensagem + "\n", nivel)
        self.txt.see("end")
        self.txt.config(state="disabled")


# ══════════════════════════════════════════════════════════════════
# ENTRY POINT
# ══════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()          # esconde a janela enquanto valida config
    if _config_error:
        messagebox.showerror(
            "AutoVoxis — Erro de Configuração",
            str(_config_error)
        )
        raise SystemExit(1)
    root.deiconify()
    ui   = AutoVoxisUI(root)
    root.mainloop()