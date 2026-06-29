#!/usr/bin/env python3
"""
ExtratoSync Desktop v2.0
Leitor e Conversor de Extratos Bancários para Excel (.xlsx)
Parsers reais: Banco Inter (CSV, PDF) e Mercado Pago Cartão (PDF) [BETA]
Outros bancos: Em breve
"""

import customtkinter as ctk
from tkinter import filedialog, messagebox
from dataclasses import dataclass, field
from typing import List, Optional, Dict
import os, re, csv, io, sys
from datetime import datetime

# ─── DEPENDÊNCIAS OPCIONAIS ──────────────────────────────────────────────────
# Tenta importar as bibliotecas necessárias; se falhar, sinaliza para alertar o usuário.
try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# Configurações visuais iniciais do CustomTkinter
ctk.set_appearance_mode("light")    # <--- É AQUI que muda de "dark" para "light"
ctk.set_default_color_theme("blue") # <--- Deixe "blue" aqui, não altere essa!

# ─── CORES ───────────────────────────────────────────────────────────────────
ACCENT       = "#00A884"
ACCENT_HOVER = "#008F71"
INTER_GREEN  = "#00A884"
MPAGO_BLUE   = "#009EE3"
ITAU_ORANGE  = "#EC7000"
BRADESCO_RED = "#CC0000"
BTG_NAVY     = "#003087"

# ─── INSTITUIÇÕES ────────────────────────────────────────────────────────────
INSTITUTIONS = {
    "Inter – Conta Corrente": {
        "color": INTER_GREEN, "status": "✅ Disponível",
        "formats": "CSV", "type": "conta",
        "logo_url": "banco-inter.png",
        "parser": "inter_conta",
    },
    # -----> ADICIONE ESTE BLOCO AQUI <-----
    "Inter – Cartão de Crédito": {
        "color": INTER_GREEN, "status": "✅ Disponível",
        "formats": "PDF", "type": "cartao",
        "logo_url": "banco-inter.png",
        "parser": "inter_cartao",
    },
    # --------------------------------------
    "Mercado Pago – Cartão": {
    # ... resto do código
        "color": MPAGO_BLUE, "status": "🔜 Em breve",
        "formats": "A definir", "type": "cartao",
        "logo_url": "mercado-pago.png",
        "parser": "mpago_cartao",
    },
    "Itaú – Conta Corrente": {
        "color": ITAU_ORANGE, "status": "✅ Disponível",
        "formats": "PDF", "type": "conta",
        "logo_url": "itau.png",
        "parser": "itau_conta",
    },
    "Bradesco – Conta Corrente": {
        "color": BRADESCO_RED, "status": "✅ Disponível",
        "formats": "CSV", "type": "conta",
        "logo_url": "bradesco.png",
        "parser": "bradesco_conta",
    },
    "BTG Pactual – Conta": {
        "color": BTG_NAVY, "status": "🔜 Em breve",
        "formats": "A definir", "type": "conta",
        "logo_url": "BTG.png",
        "parser": None,
    },
}

# ─── PARSERS (LEITORES DE DADOS) ──────────────────────────────────────────────
# Os parsers agora retornam "Entrada" e "Saída" como valores puramente numéricos (float)
# ou None (se zerado), abolindo a formatação em texto com "R$".

def parse_inter_csv(filepath: str) -> List[Dict]:
    """Lê o arquivo CSV exportado nativamente pelo Banco Inter."""
    rows = []
    # Usando utf-8-sig para lidar com o BOM automático gerado pelo Excel/Windows
    with open(filepath, encoding="utf-8-sig", errors="replace") as f:
        content = f.read()
    
    lines = content.splitlines()
    data_start = None
    
    # Encontra a linha de cabeçalho
    for i, ln in enumerate(lines):
        if "Data Lançamento" in ln or "Data Lancamento" in ln:
            data_start = i
            break
            
    if data_start is None:
        raise ValueError("Cabeçalho não encontrado no CSV do Inter.")
        
    reader = csv.DictReader(lines[data_start:], delimiter=";")
    
    for row in reader:
        # Limpa espaços das chaves e valores
        row = {k.strip(): v.strip() for k, v in row.items() if k}
        
        # Identificação flexível das colunas do Inter
        data_key  = next((k for k in row if "Data"   in k), None)
        hist_key  = next((k for k in row if "Hist"   in k), None)
        desc_key  = next((k for k in row if "Descri" in k), None)
        valor_key = next((k for k in row if "Valor"  in k), None)
        
        if not data_key or not valor_key:
            continue
            
        data_str  = row.get(data_key, "").strip()
        historico = row.get(hist_key, "").strip() if hist_key else ""
        descricao = row.get(desc_key, "").strip() if desc_key else ""
        valor_str = row.get(valor_key, "0").strip().replace(".", "").replace(",", ".")
        
        if not data_str:
            continue
            
        try:
            dt = datetime.strptime(data_str, "%d/%m/%Y")
        except ValueError:
            continue
            
        try:
            valor = float(valor_str)
        except ValueError:
            valor = 0.0
            
        descricao_full = f"{historico} – {descricao}" if historico and descricao else (historico or descricao)
        
        # Converte valores diretos em float para o Excel reconhecer como Número
        entrada = valor if valor > 0 else None
        saida   = abs(valor) if valor < 0 else None
        
        rows.append({
            "Data":      dt.strftime("%d/%m/%Y"),
            "Entrada":   entrada,
            "Saída":     saida,
            "Descrição": descricao_full,
        })
    return rows


def parse_inter_pdf(filepath: str) -> List[Dict]:
    """Identifica se o PDF é nativo (texto) ou imagem, direcionando para o parser correto."""
    if not HAS_PDFPLUMBER:
        raise RuntimeError(
            f"pdfplumber não encontrado.\n"
            f"Execute: {sys.executable} -m pip install pdfplumber\n"
            f"e reinicie o programa.")

    # Tenta ler como texto nativo primeiro (mais rápido e preciso)
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text and len(text.strip()) > 50:
                return _parse_inter_pdf_texto(filepath)

    # Se não houver texto extraível, o PDF é uma imagem (scanner)
    return _parse_inter_pdf_ocr(filepath)

def parse_inter_cartao_pdf(filepath: str) -> List[Dict]:
    """Lê o extrato/fatura de Cartão de Crédito do Banco Inter em PDF."""
    if not HAS_PDFPLUMBER:
        raise RuntimeError("pdfplumber não encontrado. Execute o pip install.")

    rows = []
    # Mapeamento de meses, incluindo "mal" que é um erro comum de OCR/extração para "mai"
    MESES = {
        "jan": "01", "fev": "02", "mar": "03", "abr": "04", "mai": "05", "mal": "05",
        "jun": "06", "jul": "07", "ago": "08", "set": "09", "out": "10", "nov": "11", "dez": "12"
    }

    # Regex para capturar: DD de mmm. AAAA | Descrição | [+] R$ Valor
    # Ex: "09 de mai. 2026 ABAST SHELL BOX R$ 248,23"
    # Ex: "11 de mai. 2026 PAGTO DEBITO AUTOMATICO + R$ 1.866,03"
    RE_LINHA = re.compile(
        r'^(\d{2})\s+de\s+([a-zA-Z]{3})\.?\s+(\d{4})\s+(.+?)\s+(\+)?\s*R\$\s*([\d.,]+)$',
        re.IGNORECASE
    )

    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            # layout=True ajuda a manter os espaçamentos das colunas nativas do PDF
            text = page.extract_text(layout=True) or page.extract_text() or ""
            
            for line in text.splitlines():
                line = line.strip()
                if not line:
                    continue

                m = RE_LINHA.search(line)
                if m:
                    dia = m.group(1)
                    mes_str = m.group(2).lower()
                    ano = m.group(3)
                    desc = m.group(4).strip()
                    is_pagamento = bool(m.group(5)) # Se tem '+' é entrada/pagamento da fatura
                    valor_str = m.group(6)

                    mes = MESES.get(mes_str)
                    if not mes:
                        continue 

                    data_formatada = f"{dia}/{mes}/{ano}"

                    try:
                        valor = float(valor_str.replace('.', '').replace(',', '.'))
                    except ValueError:
                        continue

                    # Valores muito baixos ignorados por segurança (sujeira)
                    if abs(valor) < 0.01:
                        continue

                    # O que for compra vai para Saída, pagamentos da fatura/estornos vão para Entrada
                    entrada = valor if is_pagamento else None
                    saida = valor if not is_pagamento else None

                    # Filtro para ignorar linhas totalizadoras indesejadas
                    if "Total CARTÃO" in desc.upper():
                        continue

                    rows.append({
                        "Data": data_formatada,
                        "Entrada": entrada,
                        "Saída": saida,
                        "Descrição": desc
                    })

    return rows

def _parse_inter_pdf_texto(filepath: str) -> List[Dict]:
    """Extrai transações de um PDF do Banco Inter que possui texto selecionável."""
    MESES = {
        "janeiro":1, "fevereiro":2, "março":3, "abril":4, "maio":5, "junho":6,
        "julho":7, "agosto":8, "setembro":9, "outubro":10, "novembro":11, "dezembro":12
    }
    IGNORAR = [
        "Fale com a gente", "SAC:", "Ouvidoria", "Deficiência", "0800",
        "Saldo total", "Saldo disponível", "Saldo bloqueado", "bloqueado + disponível",
        "Valor", "Saldo por transação", "Solicitado em",
    ]

    def normaliza_valor(s):
        """Converte strings monetárias como '-R$ 1.000,50' para floats nativos."""
        neg = s.strip().startswith("-")
        num = re.sub(r'[^\d,]', '', s).replace(',', '.')
        parts = num.split('.')
        if len(parts) > 2:
            num = ''.join(parts[:-1]) + '.' + parts[-1]
        try:
            return float(num) * (-1 if neg else 1)
        except ValueError:
            return 0.0

    rows = []
    current_date = None
    pending_desc = None

    # Expressões regulares para varrer as linhas do extrato
    RE_COMPLETO = re.compile(r'^(.+?)\s{2,}(-?R\$\s*[\d.,]+)\s+(-?R\$\s*[\d.,]+)\s*$')
    RE_VALOR    = re.compile(r'^(-?R\$\s*[\d.,]+)\s*$')

    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            for line in text.splitlines():
                line = line.strip()
                if not line or any(ign in line for ign in IGNORAR):
                    continue
                
                # Identifica divisores de data, ex: "15 de janeiro de 2026"
                m_data = re.match(r'^(\d{1,2})\s+de\s+(\w+)\s+de\s+(\d{4})', line, re.IGNORECASE)
                if m_data:
                    pending_desc = None
                    mes = MESES.get(m_data.group(2).lower(), 0)
                    if mes:
                        current_date = f"{int(m_data.group(1)):02d}/{mes:02d}/{m_data.group(3)}"
                    continue
                    
                if not current_date:
                    continue
                
                # Caso a linha tenha "Descrição + Valor + Saldo"
                m = RE_COMPLETO.match(line)
                if m:
                    pending_desc = None
                    valor = normaliza_valor(m.group(2))
                    if abs(valor) < 0.001:
                        continue
                        
                    e = valor if valor > 0 else None
                    s = abs(valor) if valor < 0 else None
                    
                    rows.append({
                        "Data": current_date, 
                        "Entrada": e, 
                        "Saída": s,
                        "Descrição": m.group(1).strip().strip('"')
                    })
                    continue
                
                # Caso o valor esteja solto e havia descrição na linha anterior
                m = RE_VALOR.match(line)
                if m and pending_desc:
                    valor = normaliza_valor(m.group(1))
                    if abs(valor) > 0.001:
                        e = valor if valor > 0 else None
                        s = abs(valor) if valor < 0 else None
                        
                        rows.append({
                            "Data": current_date, 
                            "Entrada": e,
                            "Saída": s,
                            "Descrição": pending_desc
                        })
                    pending_desc = None
                    continue
                
                # Acumula texto como possível descrição da transação
                if ('"' in line or ':' in line) and not RE_VALOR.match(line):
                    pending_desc = line.strip().strip('"')
                else:
                    pending_desc = None
                    
    return rows


def _parse_inter_pdf_ocr(filepath: str) -> List[Dict]:
    """Usa OCR para interpretar PDFs baseados em imagem (scanners/fotos)."""
    try:
        import pytesseract
        pytesseract.pytesseract.tesseract_cmd = '/usr/bin/tesseract' # Dependência de sistema
        from pdf2image import convert_from_path
    except ImportError as e:
        raise RuntimeError(
            f"Para PDFs formato imagem, instale:\n"
            f"  {sys.executable} -m pip install pytesseract pdf2image\n"
            f"E também o motor Tesseract nativo.\nErro: {e}")

    MESES = {
        "janeiro":1,"fevereiro":2,"março":3,"abril":4,"maio":5,"junho":6,
        "julho":7,"agosto":8,"setembro":9,"outubro":10,"novembro":11,"dezembro":12
    }
    IGNORAR = [
        "fale com a gente","sac:","ouvidoria","deficiência","0800",
        "saldo total","saldo disponível","saldo bloqueado","bloqueado + disponível",
        "valor","saldo por transação","solicitado em","nter","inter ",
    ]

    def normaliza_valor(s):
        s = s.strip()
        neg = s.startswith("-") or s.startswith("—") or s.startswith("«") or s.startswith('"')
        num = re.sub(r'[^\d,]', '', s).replace(',', '.')
        parts = num.split('.')
        if len(parts) > 2:
            num = ''.join(parts[:-1]) + '.' + parts[-1]
        try:
            return float(num) * (-1 if neg else 1)
        except ValueError:
            return 0.0

    RE_DOIS_VALS = re.compile(r'^(.+?)\s{2,}(-?R\$\s*[\d.,]+)\s{2,}(-?R\$\s*[\d.,]+)\s*$')
    RE_UM_VAL   = re.compile(r'^(.+?)\s{2,}(-?R\$\s*[\d.,]+)\s*$')
    RE_FIM_VAL  = re.compile(r'^(.+?)\s+([-—«]?R\$\s*[\d.,]+)\s*$')

    rows = []
    current_date = None
    seen = set()  # Proteção contra duplicatas comuns em falhas de sobreposição do OCR

    pages = convert_from_path(filepath, dpi=200)
    for page_img in pages:
        text = pytesseract.image_to_string(page_img, lang='por')
        for line in text.splitlines():
            line = line.strip()
            if not line or any(ign in line.lower() for ign in IGNORAR):
                continue

            m_data = re.match(r'^(\d{1,2})\s+de\s+(\w+)\s+de\s+(\d{4})', line, re.IGNORECASE)
            if m_data:
                mes = MESES.get(m_data.group(2).lower(), 0)
                if mes:
                    current_date = f"{int(m_data.group(1)):02d}/{mes:02d}/{m_data.group(3)}"
                continue

            if not current_date:
                continue

            descricao = ""
            valor = 0.0

            m = RE_DOIS_VALS.match(line)
            if m:
                descricao = m.group(1).strip().strip('"')
                valor = normaliza_valor(m.group(2))
            else:
                m = RE_UM_VAL.match(line)
                if m:
                    descricao = m.group(1).strip().strip('"')
                    valor = normaliza_valor(m.group(2))
                else:
                    m = RE_FIM_VAL.match(line)
                    if m:
                        descricao = m.group(1).strip().strip('"')
                        valor = normaliza_valor(m.group(2))

            if not descricao or abs(valor) < 0.001:
                continue

            # Evita registrar a mesma transação repedidas vezes na quebra de página
            chave = f"{current_date}|{descricao[:40]}|{valor:.2f}"
            if chave in seen:
                continue
            seen.add(chave)

            e = valor if valor > 0 else None
            s = abs(valor) if valor < 0 else None
            
            rows.append({
                "Data":      current_date,
                "Entrada":   e,
                "Saída":     s,
                "Descrição": descricao,
            })

    return rows

def parse_bradesco_csv(filepath: str) -> List[Dict]:
    """Lê o arquivo CSV exportado nativamente pelo Bradesco."""
    rows = []
    
    # Tenta ler com a codificação do Windows ou padrão do Excel (geralmente usado pelo Bradesco)
    try:
        with open(filepath, encoding="utf-8-sig", errors="replace") as f:
            content = f.read()
    except UnicodeDecodeError:
        with open(filepath, encoding="latin1", errors="replace") as f:
            content = f.read()
            
    lines = content.splitlines()
    data_start = None
    
    # Encontra exatamente onde a tabela real começa
    for i, ln in enumerate(lines):
        if "Data" in ln and "Histórico" in ln and "Crédito" in ln and "Débito" in ln:
            data_start = i
            break
            
    if data_start is None:
        raise ValueError("Cabeçalho não encontrado no CSV do Bradesco.")
        
    reader = csv.DictReader(lines[data_start:], delimiter=";")
    RE_DATA = re.compile(r'^\d{2}/\d{2}/\d{4}$')
    
    for row in reader:
        # Limpa possíveis espaços ocultos nas chaves da tabela
        row = {k.strip(): v for k, v in row.items() if k}
        
        # Identificação das colunas
        data_key = next((k for k in row.keys() if "Data" in k), None)
        hist_key = next((k for k in row.keys() if "Histórico" in k), None)
        cred_key = next((k for k in row.keys() if "Crédito" in k), None)
        deb_key  = next((k for k in row.keys() if "Débito" in k), None)
        
        if not data_key or not hist_key:
            continue
            
        data_str = str(row.get(data_key, "")).strip()
        
        # Se a coluna 'Data' não for uma data válida, é texto de rodapé e devemos ignorar
        if not RE_DATA.match(data_str):
            continue
            
        historico = str(row.get(hist_key, "")).strip()
        
        cred_str = str(row.get(cred_key, "")).strip().replace('.', '').replace(',', '.')
        deb_str  = str(row.get(deb_key, "")).strip().replace('.', '').replace(',', '.')
        
        entrada = None
        saida = None
        
        # Converte crédito em Entrada Float
        if cred_str:
            try:
                entrada = float(cred_str)
                if entrada == 0.0: entrada = None
            except ValueError: pass
            
        # Converte débito em Saída Float
        if deb_str:
            try:
                saida = float(deb_str)
                if saida == 0.0: saida = None
            except ValueError: pass
            
        # Não registrar a linha de "Saldo anterior" zerada
        if not entrada and not saida and "LANC. 0" in historico.upper():
            continue
            
        rows.append({
            "Data": data_str,
            "Entrada": entrada,
            "Saída": saida,
            "Descrição": historico
        })
        
    return rows

def parse_mpago_pdf(filepath: str) -> List[Dict]:
    """Leitor experimental para extrato de cartão de crédito do Mercado Pago."""
    if not HAS_PDFPLUMBER:
        raise RuntimeError("pdfplumber não encontrado. Execute o pip install.")
        
    rows = []
    with pdfplumber.open(filepath) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)
        
    m_venc = re.search(r'Vence\w*\s+em\s+\d{2}/\d{2}/(\d{4})', full_text)
    vencimento_ano = int(m_venc.group(1)) if m_venc else datetime.now().year
    
    cartao_block = re.search(r'Cartão Visa.*?(?=Total\b|\Z)', full_text, re.DOTALL | re.IGNORECASE)
    bloco = cartao_block.group(0) if cartao_block else full_text
    
    pattern = re.compile(
        r'(\d{2}/\d{2})\s+(.+?)(?:\s+Parcela\s+(\d+\s+de\s+\d+))?\s+R\$\s*([\d.,]+)',
        re.IGNORECASE)
        
    for m in pattern.finditer(bloco):
        data_mm_dd = m.group(1)
        descricao  = m.group(2).strip()
        parcela    = m.group(3)
        valor_str  = m.group(4).replace(".", "").replace(",", ".")
        
        try:
            dt = datetime.strptime(f"{data_mm_dd}/{vencimento_ano}", "%d/%m/%Y")
            valor = float(valor_str)
        except ValueError:
            continue
            
        if valor < 0.01:
            continue
            
        if parcela:
            descricao += f" [Parcela {parcela.strip()}]"
            
        rows.append({
            "Data":      dt.strftime("%d/%m/%Y"),
            "Entrada":   None,
            "Saída":     valor, # Tratado puramente como Float
            "Descrição": descricao,
        })
    return rows

def parse_itau_pdf(filepath: str) -> List[Dict]:
    """Leitor de extratos em PDF do Itaú (Conta Corrente)."""
    if not HAS_PDFPLUMBER:
        raise RuntimeError("pdfplumber não encontrado. Execute o pip install.")
        
    rows = []
    RE_DATA = re.compile(r'^(\d{2}/\d{2}/\d{4})$')
    # Captura valores como 2.700,00 ou -1.305,31
    RE_VALOR = re.compile(r'^(-?[\d]{1,3}(?:\.[\d]{3})*,\d{2})$')

    with pdfplumber.open(filepath) as pdf:
        full_text = "\n".join(page.extract_text() or "" for page in pdf.pages)
        
    # Limpa as quebras de coluna do Itaú (os símbolos " | ") e linhas vazias
    linhas = [ln.strip().strip('|').strip() for ln in full_text.splitlines() if ln.strip() and ln.strip() != '|']

    i = 0
    while i < len(linhas):
        linha = linhas[i]

        # Caso 1: Leitura na mesma linha (ex: "15/06/2026 REMUNERACAO 2.700,00")
        m_single = re.match(r'^(\d{2}/\d{2}/\d{4})\s+(.+?)\s+(-?[\d]{1,3}(?:\.[\d]{3})*,\d{2})(?:\s.*)?$', linha)
        if m_single:
            desc = m_single.group(2).strip()
            if "SALDO DO DIA" not in desc.upper() and "SALDO EM CONTA" not in desc.upper():
                valor = float(m_single.group(3).replace('.', '').replace(',', '.'))
                rows.append({
                    "Data":      m_single.group(1),
                    "Entrada":   valor if valor > 0 else None,
                    "Saída":     abs(valor) if valor < 0 else None,
                    "Descrição": desc
                })
            i += 1
            continue

        # Caso 2: Leitura quebrada (Data numa linha, desc na outra, valor na outra - padrão da tabela do Itaú)
        if RE_DATA.match(linha):
            data = linha
            if i + 1 < len(linhas):
                desc = linhas[i+1]
                # Ignora a linha de saldo diário
                if "SALDO DO DIA" in desc.upper() or "SALDO EM CONTA" in desc.upper():
                    i += 2
                    continue

                if i + 2 < len(linhas):
                    val_str = linhas[i+2]
                    if RE_VALOR.match(val_str):
                        valor = float(val_str.replace('.', '').replace(',', '.'))
                        rows.append({
                            "Data":      data,
                            "Entrada":   valor if valor > 0 else None,
                            "Saída":     abs(valor) if valor < 0 else None,
                            "Descrição": desc
                        })
                        i += 3
                        continue
        i += 1

    return rows

def parse_inter_ofx(filepath: str) -> List[Dict]:
    """Stub (rascunho) obrigatório para evitar falhas caso subam OFX do inter."""
    raise NotImplementedError("A leitura de arquivos OFX será adicionada na próxima versão.")


def parse_file(filepath: str, institution: str, doc_type: str) -> List[Dict]:
    """Encaminha o arquivo para o parser adequado dependendo do banco e da extensão."""
    info   = INSTITUTIONS.get(institution, {})
    parser = info.get("parser")
    ext    = os.path.splitext(filepath)[1].lower()
    
    if parser == "inter_conta":
        if ext == ".csv":   return parse_inter_csv(filepath)
        elif ext == ".ofx": return parse_inter_ofx(filepath)
        elif ext == ".pdf": return parse_inter_pdf(filepath)
        else: raise ValueError(f"Formato {ext} não suportado para Inter Conta.")
    # -----> ADICIONE ESTE BLOCO AQUI <-----
    elif parser == "inter_cartao":
        if ext == ".pdf": return parse_inter_cartao_pdf(filepath)
        else: raise ValueError("Inter Cartão suporta apenas arquivo PDF.")
    # --------------------------------------
    elif parser == "mpago_cartao":
        if ext == ".pdf":   return parse_mpago_pdf(filepath)
        else: raise ValueError("Mercado Pago só suporta PDF no momento.")
        
    elif parser == "itau_conta":
        if ext == ".pdf":   return parse_itau_pdf(filepath)
        else: raise ValueError("Itaú suporta apenas PDF nesta versão.")

    # ------ ADICIONE ESTE BLOCO AQUI ------ 
    elif parser == "bradesco_conta":
        if ext == ".csv": return parse_bradesco_csv(filepath)
        else: raise ValueError("O Bradesco só suporta arquivo CSV no momento.")
    # --------------------------------------

    else:
        raise NotImplementedError(f"Parser para '{institution}' ainda não implementado.")


# ─── EXPORTAÇÃO EXCEL (OPENPYXL) ──────────────────────────────────────────────

def export_to_xlsx(rows: List[Dict], output_path: str):
    """
    Grava os dados estruturados diretamente no Excel.
    Aplica formatos nativos numéricos (para contas) a todas as transações,
    dispensando a formatação do Python em formato string.
    """
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl não encontrado. Instale-o via pip.")
        
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extrato"
    
    headers     = ["Data", "Entrada", "Saída", "Descrição"]
    header_fill = PatternFill("solid", fgColor="1A5C4B")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    
    # Define as bordas das tabelas
    border_thin = Border(
        left=Side(style="thin", color="DDDDDD"), right=Side(style="thin", color="DDDDDD"),
        bottom=Side(style="thin", color="DDDDDD"), top=Side(style="thin", color="DDDDDD"),
    )
    
    # Preenche o cabeçalho
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_thin
    ws.row_dimensions[1].height = 22
    
    alt_fill = PatternFill("solid", fgColor="F0F7F4")
    
    # Preenche os dados extraídos
    for r_idx, row in enumerate(rows, 2):
        fill = alt_fill if r_idx % 2 == 0 else PatternFill()
        
        for col, key in enumerate(headers, 1):
            valor = row.get(key)
            cell = ws.cell(row=r_idx, column=col, value=valor)
            cell.border = border_thin
            cell.alignment = Alignment(vertical="center")
            
            if fill.fill_type: 
                cell.fill = fill
                
            # Tratamento numérico CRÍTICO para Excel
            # A máscara '#,##0.00' faz o Excel exibir com separador de milhar (.) e decimal (,)
            # baseado no idioma (pt-br) do usuário sem converter o número em texto.
            if key in ("Entrada", "Saída"):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if isinstance(valor, (int, float)):
                    cell.number_format = '#,##0.00' 

    # Linha de Totais inferior
    total_row = len(rows) + 2
    ws.cell(row=total_row, column=1, value="TOTAIS").font = Font(bold=True)
    
    for col_idx in [2, 3]:
        col_letter = get_column_letter(col_idx)
        # Inserindo fórmula de SOMA no Excel
        cell = ws.cell(row=total_row, column=col_idx, value=f'=SUM({col_letter}2:{col_letter}{total_row-1})')
        cell.font = Font(bold=True)
        cell.number_format = '#,##0.00' # Garante o formato numérico correto para os totais também

    # Larguras visuais das colunas
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 60
    
    wb.save(output_path)


# ─── CLASSES DE CONTROLE ─────────────────────────────────────────────────────

@dataclass
class QueuedFile:
    """Representa um arquivo selecionado pelo usuário na fila de extração."""
    path:        str
    institution: str = "Inter – Conta Corrente"
    doc_type:    str = "Conta Corrente"
    status:      str = "Aguardando"
    rows:        List[Dict] = field(default_factory=list)
    error:       str = ""

    @property
    def name(self): return os.path.basename(self.path)
    @property
    def ext(self):  return os.path.splitext(self.path)[1].lower()


# ─── WIDGETS DE UI ───────────────────────────────────────────────────────────

class FileRow(ctk.CTkFrame):
    """Componente visual que gerencia cada arquivo listado na tela de Importação."""
    def __init__(self, master, fobj: QueuedFile, remove_cb, change_cb):
        super().__init__(master, corner_radius=14,
                         fg_color=("#FFFFFF","#16171C"),
                         border_width=1, border_color=("#E5E7F0","#2A2D3A"))
        self.fobj = fobj
        self.grid_columnconfigure(2, weight=1)
        
        # Tags de cores para o tipo de arquivo importado
        ext_colors = {".pdf":("#D9534F","#FF7B7B"), ".csv":("#2EA36B","#5FD4A0"),
                      ".xlsx":("#2563EB","#60A5FA"), ".ofx":("#7C3AED","#C084FC")}
        ec = ext_colors.get(fobj.ext, ("#888","#AAA"))
        
        ctk.CTkLabel(self, text=fobj.ext[1:].upper(), width=52, height=30,
                     corner_radius=8, fg_color=ec[0], text_color="white",
                     font=ctk.CTkFont(size=11, weight="bold")).grid(row=0,column=0,padx=(12,8),pady=10)
                     
        ctk.CTkLabel(self, text=fobj.name, anchor="w",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(row=0,column=1,sticky="ew")
                     
        # Menu individual para o usuário decidir qual a instituição / parser deste arquivo
        inst_menu = ctk.CTkOptionMenu(self, values=list(INSTITUTIONS.keys()), width=210,
                                      command=lambda v: self._set_institution(v))
        inst_menu.set(fobj.institution)
        inst_menu.grid(row=0, column=2, padx=8)
        
        self.type_menu = ctk.CTkOptionMenu(
            self, values=["Conta Corrente","Cartão de Crédito"], width=160,
            command=lambda v: setattr(fobj, "doc_type", v))
        self.type_menu.set(fobj.doc_type)
        self.type_menu.grid(row=0, column=3, padx=4)
        
        self.status_lbl = ctk.CTkLabel(self, text=f"● {fobj.status}", width=100,
                                       font=ctk.CTkFont(size=11), text_color=("#888","#AAA"))
        self.status_lbl.grid(row=0, column=4, padx=4)
        
        ctk.CTkButton(self, text="✕", width=32, height=30,
                      fg_color=("#EEF0F5","#222533"), hover_color=("#FFE4E4","#3A1F1F"),
                      text_color=("#555","#CCC"),
                      command=lambda: remove_cb(fobj)).grid(row=0, column=5, padx=(4,12))

    def _set_institution(self, v):
        self.fobj.institution = v
        info = INSTITUTIONS.get(v, {})
        if info.get("type") == "cartao":
            self.type_menu.set("Cartão de Crédito")
            self.fobj.doc_type = "Cartão de Crédito"
        else:
            self.type_menu.set("Conta Corrente")
            self.fobj.doc_type = "Conta Corrente"

    def set_status(self, status, color=("#888","#AAA")):
        self.fobj.status = status
        self.status_lbl.configure(text=f"● {status}", text_color=color)


# ─── APLICATIVO PRINCIPAL ────────────────────────────────────────────────────

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("ExtratoSync Desktop v2")
        self.geometry("1440x900")
        self.minsize(1100, 700)
        self.configure(fg_color=("#F0F2F7","#0E0F14"))
        
        self.files: List[QueuedFile] = []
        
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        
        self._build_sidebar()
        self._build_main()
        self._show_page("Importar")

    def _build_sidebar(self):
        sb = ctk.CTkFrame(self, width=260, corner_radius=0, fg_color=("#FAFBFE","#12131A"))
        sb.grid(row=0, column=0, sticky="nsew")
        sb.grid_propagate(False)
        sb.grid_rowconfigure(9, weight=1)
        
        lw = ctk.CTkFrame(sb, fg_color="transparent")
        lw.grid(row=0, column=0, sticky="ew", padx=20, pady=(22,10))
        lw.grid_columnconfigure(1, weight=1)
        
        mark = ctk.CTkFrame(lw, width=42, height=42, corner_radius=14, fg_color=ACCENT)
        mark.grid(row=0, column=0, padx=(0,12))
        ctk.CTkLabel(mark, text="ES", font=ctk.CTkFont(size=16, weight="bold"),
                     text_color="white").place(relx=.5, rely=.5, anchor="center")
                     
        lt = ctk.CTkFrame(lw, fg_color="transparent")
        lt.grid(row=0, column=1, sticky="w")
        ctk.CTkLabel(lt, text="ExtratoSync", font=ctk.CTkFont(size=17, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(lt, text="Leitor Bancário v2.0", font=ctk.CTkFont(size=11),
                     text_color=("#777","#999")).pack(anchor="w")
                     
        ctk.CTkLabel(sb, text="MENU", font=ctk.CTkFont(size=10, weight="bold"),
                     text_color=("#AAAABB","#555")).grid(row=1, column=0, sticky="w", padx=24, pady=(18,6))
                     
        self.nav_btns = {}
        # Navegação Lateral
        for idx, (label, icon) in enumerate([
            ("Importar","📥"),("Histórico","📋"),("Bancos","🏦"),("Configurações","⚙️")
        ], start=2):
            btn = ctk.CTkButton(sb, text=f" {icon}  {label}", height=44, corner_radius=14,
                                fg_color="transparent", hover_color=("#EEF0FA","#1E2030"),
                                anchor="w", font=ctk.CTkFont(size=14, weight="bold"),
                                text_color=("#2A2D3E","#E0E4F0"),
                                command=lambda l=label: self._show_page(l))
            btn.grid(row=idx, column=0, sticky="ew", padx=14, pady=4)
            self.nav_btns[label] = btn
            
        # Resumo da Fila na base da barra lateral
        self.queue_card = ctk.CTkFrame(sb, corner_radius=16, fg_color=("#EEF0FA","#1A1C26"),
                                       border_width=1, border_color=("#D8DAF0","#252840"))
        self.queue_card.grid(row=10, column=0, sticky="ew", padx=14, pady=16)
        self.queue_card.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(self.queue_card, text="Fila de importação",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(row=0,column=0,sticky="w",padx=14,pady=(12,2))
        self.queue_lbl = ctk.CTkLabel(self.queue_card, text="0 arquivos",
                                      font=ctk.CTkFont(size=12), text_color=("#777","#999"))
        self.queue_lbl.grid(row=1, column=0, sticky="w", padx=14, pady=(0,10))
        
    def _build_main(self):
        self.main = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.main.grid(row=0, column=1, sticky="nsew")
        self.main.grid_rowconfigure(1, weight=1)
        self.main.grid_columnconfigure(0, weight=1)
        
        tb = ctk.CTkFrame(self.main, height=68, corner_radius=0, fg_color=("#F7F9FE","#10111A"))
        tb.grid(row=0, column=0, sticky="ew")
        tb.grid_columnconfigure(0, weight=1)
        self.header_lbl = ctk.CTkLabel(tb, text="Importar", font=ctk.CTkFont(size=26, weight="bold"))
        self.header_lbl.grid(row=0, column=0, sticky="w", padx=28, pady=16)
        
        # Botão fixo no topo p/ exportar Excel
        self.export_btn = ctk.CTkButton(tb, text="⬇  Exportar .xlsx", width=160, height=40,
                                        fg_color=ACCENT, hover_color=ACCENT_HOVER,
                                        command=self._do_export)
        self.export_btn.grid(row=0, column=1, padx=(0,28))
        
        pc = ctk.CTkFrame(self.main, fg_color="transparent")
        pc.grid(row=1, column=0, sticky="nsew", padx=22, pady=(8,18))
        pc.grid_rowconfigure(0, weight=1)
        pc.grid_columnconfigure(0, weight=1)
        
        self.pc = pc
        self.pages = {
            "Importar":      self._build_import_page(),
            "Histórico":     self._build_history_page(),
            "Bancos":        self._build_banks_page(),
            "Configurações": self._build_settings_page(),
        }

    

    def _build_history_page(self):
        f = ctk.CTkScrollableFrame(self.pc, fg_color="transparent")
        f.grid_columnconfigure(0, weight=1)
        self.history_inner = f
        self._render_history()
        return f

    def _render_history(self):
        for w in self.history_inner.winfo_children(): w.destroy()
        if not self.files:
            ctk.CTkLabel(self.history_inner, text="Nenhuma exportação ainda.",
                         font=ctk.CTkFont(size=14), text_color=("#888","#555")).pack(pady=60)
            return
            
        for fobj in self.files:
            row = ctk.CTkFrame(self.history_inner, corner_radius=14,
                               fg_color=("#FEFEFF","#16171E"),
                               border_width=1, border_color=("#E0E2F0","#252840"))
            row.pack(fill="x", pady=6, padx=2)
            row.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(row, text=fobj.name, font=ctk.CTkFont(size=13,weight="bold"),
                         anchor="w").grid(row=0,column=0,sticky="ew",padx=14,pady=(12,2))
            ctk.CTkLabel(row, text=f"{fobj.institution}  ·  {len(fobj.rows)} transações  ·  {fobj.status}",
                         font=ctk.CTkFont(size=12), text_color=("#777","#999"),
                         anchor="w").grid(row=1,column=0,sticky="ew",padx=14,pady=(0,12))

    def _build_banks_page(self):
        f = ctk.CTkScrollableFrame(self.pc, fg_color="transparent")
        f.grid_columnconfigure(0, weight=1)
        
        for name, info in INSTITUTIONS.items():
            card = ctk.CTkFrame(f, corner_radius=18, fg_color=("#FEFEFF","#14151E"),
                                border_width=1, border_color=("#E0E2F0","#252840"))
            card.pack(fill="x", pady=8, padx=2)
            card.grid_columnconfigure(0, weight=1)
            
            h = ctk.CTkFrame(card, fg_color="transparent")
            h.grid(row=0,column=0,sticky="ew",padx=16,pady=(14,6))
            h.grid_columnconfigure(1, weight=1)
            
            # Tenta buscar a logo; se falhar ou não tiver URL, usa o círculo colorido
            logo_img = self._get_logo(name, size=(26, 26))
            if logo_img:
                ctk.CTkLabel(h, image=logo_img, text="").grid(row=0, column=0, sticky="w", padx=(0, 12))
            else:
                ctk.CTkFrame(h, width=12, height=12, corner_radius=99,
                             fg_color=info["color"]).grid(row=0,column=0,sticky="w",padx=(6, 14))
                             
            ctk.CTkLabel(h, text=name, font=ctk.CTkFont(size=16,weight="bold"),
                         anchor="w").grid(row=0,column=1,sticky="ew")
                         
            s_color = ("#1A7A5E","#4CBFA0") if "✅" in info["status"] else \
                      ("#B45309","#FCD34D") if "🔬" in info["status"] else ("#888","#555")
            ctk.CTkLabel(h, text=info["status"], font=ctk.CTkFont(size=12),
                         text_color=s_color).grid(row=0,column=2,sticky="e")
                         
            ctk.CTkLabel(card, text=f"Formatos aceitos: {info['formats']}",
                         font=ctk.CTkFont(size=12), text_color=("#777","#999"),
                         anchor="w").grid(row=1,column=0,sticky="ew",padx=16,pady=(0,14))
        return f

    def _build_settings_page(self):
        f = ctk.CTkScrollableFrame(self.pc, fg_color="transparent")
        panel = ctk.CTkFrame(f, corner_radius=20, fg_color=("#FEFEFF","#14151E"),
                             border_width=1, border_color=("#E0E2F0","#252840"))
        panel.pack(fill="both", expand=True, padx=2)
        
        ctk.CTkLabel(panel, text="Configurações",
                     font=ctk.CTkFont(size=20,weight="bold")).pack(anchor="w",padx=18,pady=(18,12))
                     
        for title, desc in [
            ("Detectar banco automaticamente","Heurística por nome de arquivo e estrutura"),
            ("Exportar com aba de Resumo","Adiciona aba com totais de Entradas, Saídas e Saldo"),
            ("Data no formato DD/MM/AAAA","Mantém padrão brasileiro no .xlsx exportado"),
            ("Tema escuro","Alterna modo claro/escuro da interface"),
        ]:
            box = ctk.CTkFrame(panel, corner_radius=14, fg_color=("#F5F7FE","#10121A"),
                               border_width=1, border_color=("#E0E2F0","#1E2030"))
            box.pack(fill="x", padx=18, pady=6)
            box.grid_columnconfigure(0, weight=1)
            
            ctk.CTkLabel(box, text=title, font=ctk.CTkFont(size=14,weight="bold")).grid(
                row=0,column=0,sticky="w",padx=14,pady=(12,2))
                
            ctk.CTkLabel(box, text=desc, font=ctk.CTkFont(size=12), text_color=("#777","#999"),
                         wraplength=800, justify="left").grid(
                row=1,column=0,sticky="w",padx=14,pady=(0,12))
                
            sw = ctk.CTkSwitch(box, text="")
            sw.grid(row=0, column=1, rowspan=2, padx=14)
            
            # ---------------------------------------------------------
            # LIGA O BOTÃO DE TEMA ESCURO NA FUNÇÃO QUE TROCA AS CORES
            # ---------------------------------------------------------
            if title == "Tema escuro":
                sw.configure(command=self._toggle_theme)
                
            if title in ("Data no formato DD/MM/AAAA","Detectar banco automaticamente"):
                sw.select()
                
        return f

    def _section(self, parent, row, text):
        f = ctk.CTkFrame(parent, fg_color="transparent")
        f.grid(row=row, column=0, sticky="ew", pady=(12,6))
        f.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(f, text=text, font=ctk.CTkFont(size=15,weight="bold")).grid(row=0,column=0,sticky="w")
        ctk.CTkFrame(f, height=1, fg_color=("#D0D4EE","#252840")).grid(row=0,column=1,sticky="ew",padx=(12,0))

    def _show_page(self, name):
        self.header_lbl.configure(text=name)
        for n, btn in self.nav_btns.items():
            active = n == name
            btn.configure(fg_color=("#E0E4FA","#1E2238") if active else "transparent",
                          text_color=("#1A1E3A","#FFFFFF") if active else ("#2A2D3E","#E0E4F0"))
        for p in self.pages.values():
            p.grid_forget()
        self.pages[name].grid(row=0, column=0, sticky="nsew")
        self.export_btn.grid() if name == "Importar" else self.export_btn.grid_remove()
        if name == "Histórico":
            self._render_history()

    def _toggle_theme(self):
        m = ctk.get_appearance_mode().lower()
        ctk.set_appearance_mode("light" if m == "dark" else "dark")

    def _get_logo(self, bank_name, size=(45, 45)):
        """Baixa da web ou carrega localmente e remove bordas transparentes para não ficar minúscula."""
        if not hasattr(self, "logo_cache"):
            self.logo_cache = {}
            
        if bank_name in self.logo_cache:
            return self.logo_cache[bank_name]
            
        source = INSTITUTIONS[bank_name].get("logo_url")
        if source:
            try:
                from PIL import Image
                import io
                
                # 1. Carrega a imagem da Web ou Local
                if source.startswith("http://") or source.startswith("https://"):
                    import urllib.request
                    req = urllib.request.Request(source, headers={"User-Agent":"Mozilla/5.0"})
                    data = urllib.request.urlopen(req, timeout=3).read()
                    img = Image.open(io.BytesIO(data))
                else:
                    import os
                    if not os.path.exists(source):
                        print(f"Aviso: Arquivo de imagem local não encontrado -> {source}")
                        return None
                    img = Image.open(source)

                # ==========================================
                # O TRUQUE MÁGICO PARA TIRAR A BORDA VAZIA:
                # ==========================================
                img = img.convert("RGBA") # Garante que tem canal de transparência
                bbox = img.getbbox()      # Acha a caixa exata onde tem pixels não-transparentes
                if bbox:
                    img = img.crop(bbox)  # Corta toda a borda vazia ao redor

                # 2. Agora sim, redimensiona apenas a logo pura, sem espremer
                img.thumbnail(size, Image.LANCZOS)
                
                ctk_img = ctk.CTkImage(img, size=img.size)
                self.logo_cache[bank_name] = ctk_img
                return ctk_img
                
            except Exception as e:
                print(f"Erro ao processar logo '{source}': {e}")
                
        return None
    
    def _build_import_page(self):
        """Layout novo: Banco à esquerda, Botão condicional à direita."""
        frame = ctk.CTkScrollableFrame(self.pc, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        
        self._section(frame, 0, "1 — Selecione o banco e envie os arquivos")
        
        # Container dividindo a tela (Esquerda: Banco | Direita: Upload)
        step1_container = ctk.CTkFrame(frame, fg_color="transparent")
        step1_container.grid(row=1, column=0, sticky="ew", pady=(0, 20))
        step1_container.grid_columnconfigure(1, weight=1)
        
        # --- LADO ESQUERDO: Seletor de Banco ---
        bank_frame = ctk.CTkFrame(step1_container, corner_radius=16, fg_color=("#F5F7FE","#14151E"), 
                                  border_width=1, border_color=("#CDD0F0","#2A2D40"))
        bank_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        
        self.selected_bank_var = ctk.StringVar(value="Inter – Conta Corrente")
        
        self.bank_logo_label = ctk.CTkLabel(bank_frame, text="", width=60, height=60)
        self.bank_logo_label.pack(pady=(16, 5))
        
        bank_dropdown = ctk.CTkOptionMenu(bank_frame, variable=self.selected_bank_var, 
                                          values=list(INSTITUTIONS.keys()), 
                                          command=self._on_bank_change, width=220)
        bank_dropdown.pack(padx=16, pady=(0, 16))
        
        # --- LADO DIREITO: Área de Upload ---
        drop = ctk.CTkFrame(step1_container, height=130, corner_radius=16, fg_color=("#F5F7FE","#14151E"), 
                            border_width=2, border_color=("#CDD0F0","#2A2D40"))
        drop.grid(row=0, column=1, sticky="nsew")
        drop.grid_columnconfigure(0, weight=1)
        drop.grid_rowconfigure((0, 1, 2), weight=1)
        
        ctk.CTkLabel(drop, text="Clique no botão para buscar os extratos", 
                     font=ctk.CTkFont(size=15, weight="bold")).grid(row=0, column=0, pady=(16, 4))
                     
        self.upload_subtitle = ctk.CTkLabel(drop, text="Formatos suportados: .csv", 
                                            font=ctk.CTkFont(size=12), text_color=("#777","#999"))
        self.upload_subtitle.grid(row=1, column=0, pady=(0, 10))
        
        self.btn_selecionar = ctk.CTkButton(drop, text="Selecionar arquivos", width=180, height=38, 
                                            fg_color=ACCENT, hover_color=ACCENT_HOVER, 
                                            command=self._pick_files)
        self.btn_selecionar.grid(row=2, column=0, pady=(0, 16))
        
        # Força o carregamento da logo inicial
        self._on_bank_change("Inter – Conta Corrente")
                      
        # --- LISTA DE ARQUIVOS ---
        self.file_scroll = ctk.CTkScrollableFrame(frame, height=300, corner_radius=16, fg_color=("#F5F7FE","#12131C"))
        self.file_scroll.grid(row=2, column=0, sticky="ew", pady=(0,20))
        self.file_scroll.grid_columnconfigure(0, weight=1)
        
        ctk.CTkLabel(self.file_scroll, text="Nenhum arquivo adicionado.", font=ctk.CTkFont(size=13),
                     text_color=("#999","#555")).grid(row=0,column=0,sticky="w",padx=14,pady=10)
        
        return frame

    def _on_bank_change(self, selected_bank):
        """Atualiza a logo e as regras de clique dependendo do banco escolhido."""
        info = INSTITUTIONS[selected_bank]
        
        # Atualiza Imagem
        img = self._get_logo(selected_bank, size=(50, 50))
        if img:
            self.bank_logo_label.configure(image=img, text="")
        else:
            self.bank_logo_label.configure(image="", text="🏦", font=ctk.CTkFont(size=30))
            
        # Atualiza Status Visual do Botão e Texto
        if "✅" in info["status"]:
            self.upload_subtitle.configure(text=f"Formatos suportados: {info['formats']}")
            self.btn_selecionar.configure(state="normal", fg_color=ACCENT, text="Selecionar arquivos")
        else:
            self.upload_subtitle.configure(text="Em breve")
            self.btn_selecionar.configure(state="disabled", fg_color=("#555", "#444"), text="Indisponível")

    def _pick_files(self):
        """Seleciona os arquivos aplicando filtros rígidos baseados no banco selecionado."""
        selected_bank = self.selected_bank_var.get()
        info = INSTITUTIONS[selected_bank]
        
        # Dupla checagem de segurança
        if "✅" not in info["status"]:
            messagebox.showinfo("Em breve", f"A integração com {selected_bank} estará disponível em breve!")
            return

        # Filtro condicional rígido
        if selected_bank == "Inter – Conta Corrente":
            ftypes = [("Extrato Inter (CSV)", "*.csv")]
        elif selected_bank == "Itaú – Conta Corrente":
            ftypes = [("Extrato Itaú (PDF)", "*.pdf")]
        elif selected_bank == "Bradesco – Conta Corrente":        # <-- ADICIONE
            ftypes = [("Extrato Bradesco (CSV)", "*.csv")]        # <-- ESTAS
        else:                                                     # <-- TRÊS LINHAS
            ftypes = [("Suportados", "*.*")]
            
        paths = filedialog.askopenfilenames(title=f"Selecionar extrato - {selected_bank}", filetypes=ftypes)
            
        if not paths: return
        
        existing = {f.path for f in self.files}
        
        for p in paths:
            if p not in existing:
                dtype = "Cartão de Crédito" if info.get("type") == "cartao" else "Conta Corrente"
                # Ao adicionar, já amarra o arquivo ao banco selecionado no combobox
                self.files.append(QueuedFile(path=p, institution=selected_bank, doc_type=dtype))
                
        self._refresh_file_list()

    def _refresh_file_list(self):
        """Atualiza visualmente a lista de arquivos inseridos para importação."""
        for w in self.file_scroll.winfo_children():
            w.destroy()
            
        if not self.files:
            ctk.CTkLabel(self.file_scroll, text="Nenhum arquivo adicionado.",
                         font=ctk.CTkFont(size=13),
                         text_color=("#999","#555")).grid(row=0,column=0,sticky="w",padx=14,pady=10)
        else:
            self.file_rows_map = {}
            for idx, fobj in enumerate(self.files):
                fr = FileRow(self.file_scroll, fobj, self._remove_file, self._refresh_file_list)
                fr.grid(row=idx, column=0, sticky="ew", padx=4, pady=4)
                self.file_rows_map[fobj.path] = fr
                
        self.queue_lbl.configure(text=f"{len(self.files)} arquivo(s)")

    def _remove_file(self, fobj):
        self.files = [f for f in self.files if f.path != fobj.path]
        self._refresh_file_list()

    def _do_export(self):
        """Gatilho principal para extrair todos os arquivos e juntá-los num único Excel."""
        if not self.files:
            messagebox.showwarning("ExtratoSync","Adicione pelo menos um arquivo primeiro.")
            return
            
        output = filedialog.asksaveasfilename(
            title="Salvar arquivo consolidado .xlsx", defaultextension=".xlsx",
            filetypes=[("Excel","*.xlsx")])
            
        if not output: return
        
        win = ctk.CTkToplevel(self)
        win.title("Processando…")
        win.geometry("520x400")
        win.grab_set()
        win.configure(fg_color=("#F5F7FE","#12131C"))
        
        ctk.CTkLabel(win, text="Processando arquivos",
                     font=ctk.CTkFont(size=20,weight="bold")).pack(anchor="w",padx=24,pady=(22,6))
                     
        log_box = ctk.CTkTextbox(win, height=210, font=ctk.CTkFont(family="Courier",size=12))
        log_box.pack(fill="x", padx=24, pady=8)
        log_box.configure(state="disabled")
        
        pb = ctk.CTkProgressBar(win, width=460)
        pb.pack(padx=24, pady=6)
        pb.set(0)

        def log(msg):
            log_box.configure(state="normal")
            log_box.insert("end", msg+"\n")
            log_box.see("end")
            log_box.configure(state="disabled")
            win.update()

        def run():
            all_rows = []
            for i, fobj in enumerate(self.files):
                log(f"→ {fobj.name} [{fobj.institution}]")
                try:
                    rows = parse_file(fobj.path, fobj.institution, fobj.doc_type)
                    fobj.rows   = rows
                    fobj.status = f"✅ {len(rows)} linhas"
                    all_rows.extend(rows)
                    log(f"   ✅ {len(rows)} transações extraídas")
                except Exception as e:
                    fobj.status = "❌ Erro"
                    fobj.error  = str(e)
                    log(f"   ❌ {e}")
                    
                pb.set((i+1)/len(self.files))
                
                if hasattr(self, "file_rows_map") and fobj.path in self.file_rows_map:
                    color = ("#1A7A5E","#4CBFA0") if "✅" in fobj.status else ("#C00","#F77")
                    self.file_rows_map[fobj.path].set_status(fobj.status, color)
                    
            if not all_rows:
                log("\n❌ Nenhuma transação extraída. Verifique os arquivos.")
                ctk.CTkButton(win, text="Fechar", command=win.destroy,
                              fg_color=ACCENT, hover_color=ACCENT_HOVER).pack(pady=14)
                return
                
            log(f"\n📊 Total unificado: {len(all_rows)} transações")
            log(f"💾 Salvando em {os.path.basename(output)}…")
            
            try:
                export_to_xlsx(all_rows, output)
                log("✅ Arquivo consolidado exportado com sucesso!")
            except Exception as e:
                log(f"❌ Erro ao salvar o Excel: {e}")
                
            ctk.CTkButton(win, text="✅  Concluído – Fechar", command=win.destroy,
                          fg_color=ACCENT, hover_color=ACCENT_HOVER,
                          width=200, height=40).pack(pady=14)

        self.after(100, run)

# ─── ENTRY POINT ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    missing = []
    if not HAS_PDFPLUMBER: missing.append("pdfplumber")
    if not HAS_OPENPYXL:   missing.append("openpyxl")

    if missing:
        import subprocess, tkinter as tk
        from tkinter import messagebox as mb
        root = tk.Tk(); root.withdraw()
        ok = mb.askyesno(
            "Dependências faltando",
            f"Bibliotecas necessárias não encontradas:\n\n  • " +
            "\n  • ".join(missing) +
            f"\n\nInstalar agora automaticamente?")
        root.destroy()
        if ok:
            for pkg in missing:
                subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])
            os.execv(sys.executable, [sys.executable] + sys.argv)
        else:
            sys.exit(1)

    app = App()
    app.mainloop()