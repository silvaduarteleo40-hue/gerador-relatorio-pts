import sys
import os
import io
import re
import unicodedata
from datetime import date, datetime
from xml.sax.saxutils import escape as xml_escape
import pdfplumber
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image as PILImage
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage


def obter_caminho_recurso(caminho_relativo):
    """Retorna o caminho correto para arquivos de recurso, seja via Python ou no executável do PyInstaller."""
    try:
        # O PyInstaller cria uma pasta temporária e armazena o caminho nessa variável _MEIPASS
        caminho_base = sys._MEIPASS
    except Exception:
        caminho_base = os.path.abspath(".")

    return os.path.join(caminho_base, caminho_relativo)


def horas_jornada_dia(dt):
    """Retorna as horas da jornada para uma data: 9h (Seg-Qui) e 8h (Sexta)."""
    dia_semana = dt.weekday()
    if dia_semana in [0, 1, 2, 3]:   # Segunda a Quinta (9h)
        return 9.0
    if dia_semana == 4:              # Sexta-feira (8h)
        return 8.0
    return 0.0


def calcular_horas_e_hh_por_dia(colaboradores_por_dia):
    """Calcula duração total e H/H considerando apenas os dias com assinatura efetiva."""
    total_horas = 0.0
    total_hh = 0.0

    for dt in sorted(colaboradores_por_dia.keys()):
        qtd_dia = len(colaboradores_por_dia[dt])
        if qtd_dia <= 0:
            continue
        horas_dia = horas_jornada_dia(dt)
        total_horas += horas_dia
        total_hh += horas_dia * qtd_dia

    return total_horas, total_hh


def normalizar_texto(texto):
    """Remove acentos, espaços extras e converte para minúsculas para comparação."""
    texto_limpo = " ".join(str(texto).split())
    nfkd = unicodedata.normalize("NFKD", texto_limpo)
    sem_acento = "".join(c for c in nfkd if not unicodedata.combining(c))
    return sem_acento.lower()


def _identificar_secao_assinatura(norm_linha):
    """Identifica mudança de seção de assinatura de executantes/auxiliares (abertura ou revalidação)."""
    eh_encerramento = (
        "assinatura de encerramento" in norm_linha
        or "assinatura de fechamento" in norm_linha
    )
    eh_abertura_ou_revalid = (
        "assinatura de abertura" in norm_linha
        or "assinatura de revalidacao" in norm_linha
        or ("revalidacao" in norm_linha and "assinatura" in norm_linha)
    )

    if eh_abertura_ou_revalid and not eh_encerramento:
        if "executante" in norm_linha:
            return "executante"
        if "auxiliar" in norm_linha:
            return "auxiliar"
        return "outra"

    if (
        eh_encerramento
        or "lista de verificacao" in norm_linha
        or norm_linha.startswith("pte ")
    ):
        return "outra"

    return None


def _extrair_data_assinatura(norm_linha):
    """Extrai a data (objeto date) do trecho 'Assinado em: DD/MM/AAAA'."""
    m = re.search(r'assinado em:\s*(\d{2}/\d{2}/\d{4})', norm_linha)
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1), "%d/%m/%Y").date()
    except ValueError:
        return None


def extrair_colaboradores_pt(pdf, linhas_texto):
    """Extrai nomes únicos de executantes e auxiliares e o mapa de colaboradores por dia efetivo."""
    executantes = {}
    auxiliares = {}
    colaboradores_por_dia = {}
    secao_atual = None

    for pagina in pdf.pages:
        tabelas = pagina.extract_tables() or []
        for tabela in tabelas:
            for linha in tabela:
                if not linha:
                    continue
                celulas = [" ".join(str(c).split()) if c else "" for c in linha]
                texto_linha = " ".join(c for c in celulas if c)
                if not texto_linha:
                    continue

                norm_linha = normalizar_texto(texto_linha)

                nova_secao = _identificar_secao_assinatura(norm_linha)
                if nova_secao is not None:
                    secao_atual = None if nova_secao == "outra" else nova_secao
                    continue

                if secao_atual in ("executante", "auxiliar") and "assinado em:" in norm_linha:
                    nome = celulas[0].strip() if celulas else ""
                    if not nome:
                        continue
                    norm_nome = normalizar_texto(nome)
                    if (
                        "assinatura" in norm_nome
                        or norm_nome == "funcao"
                        or norm_nome.startswith("assinado em")
                    ):
                        continue

                    if secao_atual == "executante":
                        executantes.setdefault(norm_nome, nome)
                    else:
                        auxiliares.setdefault(norm_nome, nome)

                    dt_ass = _extrair_data_assinatura(norm_linha)
                    if dt_ass is not None:
                        colaboradores_por_dia.setdefault(dt_ass, set()).add(norm_nome)

    # Fallback por texto caso o PDF não tenha bordas de tabela detectáveis
    if not executantes and not auxiliares:
        secao_atual = None
        for i, linha in enumerate(linhas_texto):
            norm_linha = normalizar_texto(linha)
            nova_secao = _identificar_secao_assinatura(norm_linha)
            if nova_secao is not None:
                secao_atual = None if nova_secao == "outra" else nova_secao
                continue

            if secao_atual in ("executante", "auxiliar") and "assinado em:" in norm_linha and i > 0:
                linha_anterior = linhas_texto[i - 1].strip()
                norm_ant = normalizar_texto(linha_anterior)
                if (
                    linha_anterior
                    and "assinatura" not in norm_ant
                    and "assinado em:" not in norm_ant
                ):
                    nome = re.split(
                        r'\s+(?:Operations\s*\||Analista|Tecnico|Técnico|Engenheiro|Operador|Eletricista|Mecanico|Mecânico|Soldador|Montador|Auxiliar|Ajudante)\b',
                        linha_anterior,
                        maxsplit=1
                    )[0].strip()
                    if nome:
                        norm_nome = normalizar_texto(nome)
                        if secao_atual == "executante":
                            executantes.setdefault(norm_nome, nome)
                        else:
                            auxiliares.setdefault(norm_nome, nome)

                        dt_ass = _extrair_data_assinatura(norm_linha)
                        if dt_ass is not None:
                            colaboradores_por_dia.setdefault(dt_ass, set()).add(norm_nome)

    return executantes, auxiliares, colaboradores_por_dia


def extrair_datas_pt(pdf, linhas_texto):
    """Extrai datas planejadas e efetivas de início e fim usando tabelas da pág. 1 com fallback por texto."""
    padrao_data = r'(?<![\d-])\d{2}/\d{2}/\d{4}\b'
    inicio_plan, fim_plan, inicio_efet, fim_efet = "", "", "", ""

    # 1. Tenta extrair diretamente das tabelas da primeira página (mais preciso)
    if pdf.pages:
        tabelas_p1 = pdf.pages[0].extract_tables() or []
        for tabela in tabelas_p1:
            for r_idx, linha in enumerate(tabela):
                if not linha:
                    continue
                for c_idx, cel in enumerate(linha):
                    if not cel:
                        continue
                    norm_cel = normalizar_texto(cel)
                    texto_busca = str(cel)
                    m = re.search(padrao_data, texto_busca)
                    if not m and r_idx + 1 < len(tabela) and tabela[r_idx + 1] and c_idx < len(tabela[r_idx + 1]):
                        cel_abaixo = tabela[r_idx + 1][c_idx]
                        if cel_abaixo:
                            m = re.search(padrao_data, str(cel_abaixo))

                    data_encontrada = m.group(0) if m else ""
                    if not data_encontrada:
                        continue

                    if "data/hora planejada inicio" in norm_cel and not inicio_plan:
                        inicio_plan = data_encontrada
                    elif "data/hora planejada fim" in norm_cel and not fim_plan:
                        fim_plan = data_encontrada
                    elif "data/hora efetiva inicio" in norm_cel and not inicio_efet:
                        inicio_efet = data_encontrada
                    elif "data/hora efetiva fim" in norm_cel and not fim_efet:
                        fim_efet = data_encontrada

    # 2. Fallback por texto (tratando quando início e fim aparecem na mesma linha)
    for i, linha in enumerate(linhas_texto):
        if i + 1 >= len(linhas_texto):
            break
        norm_linha = normalizar_texto(linha)
        proxima = linhas_texto[i + 1]
        datas_prox = re.findall(padrao_data, proxima)

        if "data/hora planejada inicio" in norm_linha and "data/hora planejada fim" in norm_linha:
            if len(datas_prox) >= 1 and not inicio_plan:
                inicio_plan = datas_prox[0]
            if len(datas_prox) >= 2 and not fim_plan:
                fim_plan = datas_prox[1]
        else:
            if "data/hora planejada inicio" in norm_linha and datas_prox and not inicio_plan:
                inicio_plan = datas_prox[0]
            if "data/hora planejada fim" in norm_linha and datas_prox and not fim_plan:
                fim_plan = datas_prox[0]

        if "data/hora efetiva inicio" in norm_linha and "data/hora efetiva fim" in norm_linha:
            if len(datas_prox) >= 1 and not inicio_efet:
                inicio_efet = datas_prox[0]
            if len(datas_prox) >= 2 and not fim_efet:
                fim_efet = datas_prox[1]
        else:
            if "data/hora efetiva inicio" in norm_linha and datas_prox and not inicio_efet:
                inicio_efet = datas_prox[0]
            if "data/hora efetiva fim" in norm_linha and datas_prox and not fim_efet:
                fim_efet = datas_prox[0]

    return inicio_plan, fim_plan, inicio_efet, fim_efet


def extrair_dados_pt_nestle(caminho_pdf):
    """Extrai dados específicos das PTs no padrão Nestlé."""
    texto_completo = ""
    linhas_texto = []

    with pdfplumber.open(caminho_pdf) as pdf:
        for pagina in pdf.pages:
            t = pagina.extract_text()
            if t:
                texto_completo += t + "\n"
                linhas_texto.extend([l.strip() for l in t.split('\n') if l.strip()])

        executantes_dict, auxiliares_dict, colaboradores_por_dia = extrair_colaboradores_pt(pdf, linhas_texto)
        _, _, inicio_efet_val, fim_efet_val = extrair_datas_pt(pdf, linhas_texto)

    # 1. ID PTe
    id_pte = re.search(r'ID da PTe\s*[:\n]?\s*(\d+)', texto_completo)
    id_pte_val = id_pte.group(1) if id_pte else "N/A"

    # 2. Local
    local_val = "N/A"
    for i, linha in enumerate(linhas_texto):
        if "Local da atividade" in linha and i + 1 < len(linhas_texto):
            local_val = linhas_texto[i + 1]
            break

    # 3. Descrição da Atividade
    atividade = re.search(
        r'Descrição detalhada da atividade\s*\n\s*(.*?)(?=\nID - Modelo|\nEmpresas|\nObservação)',
        texto_completo,
        re.DOTALL
    )
    atividade_val = atividade.group(1).replace('\n', ' ').strip() if atividade else "N/A"

    # 4. Contagem e Nomes de Executantes e Auxiliares (sem duplicidade)
    executantes_nomes = list(executantes_dict.values())
    auxiliares_nomes = list(auxiliares_dict.values())

    qtd_executantes = len(executantes_dict)
    qtd_auxiliares = len(auxiliares_dict)
    todos_colaboradores = set(executantes_dict.keys()) | set(auxiliares_dict.keys())
    qtd_total_colaboradores = len(todos_colaboradores)

    # Fallback caso haja colaboradores assinados sem data legível na linha de assinatura
    if not colaboradores_por_dia and todos_colaboradores and inicio_efet_val:
        m_efet_ini = re.search(r'\d{2}/\d{2}/\d{4}', inicio_efet_val)
        if m_efet_ini:
            dt_efet = datetime.strptime(m_efet_ini.group(0), "%d/%m/%Y").date()
            colaboradores_por_dia[dt_efet] = set(todos_colaboradores)

    # 5. Datas efetivas (somente dias com assinatura de executantes/auxiliares; fallback para efetiva da pág. 1)
    if colaboradores_por_dia:
        datas_efetivas = sorted(colaboradores_por_dia.keys())
        data_inicio_exibicao = datas_efetivas[0].strftime("%d/%m/%Y")
        data_fim_exibicao = datas_efetivas[-1].strftime("%d/%m/%Y")
    else:
        m_ini = re.search(r'\d{2}/\d{2}/\d{4}', inicio_efet_val) if inicio_efet_val else None
        m_fim = re.search(r'\d{2}/\d{2}/\d{4}', fim_efet_val) if fim_efet_val else None
        data_inicio_exibicao = m_ini.group(0) if m_ini else "N/A"
        data_fim_exibicao = m_fim.group(0) if m_fim else data_inicio_exibicao

    # 6. Cálculos de Horas e H/H dia a dia (apenas dias com assinatura efetiva)
    duracao_horas, homem_hora = calcular_horas_e_hh_por_dia(colaboradores_por_dia)

    return {
        "Arquivo": os.path.basename(caminho_pdf),
        "ID PTe": id_pte_val,
        "Local": local_val,
        "Atividade": atividade_val,
        "Data Início": data_inicio_exibicao,
        "Data Fim": data_fim_exibicao,
        "Executantes": ", ".join(executantes_nomes) if executantes_nomes else "-",
        "Qtd. Executantes": qtd_executantes,
        "Auxiliares": ", ".join(auxiliares_nomes) if auxiliares_nomes else "-",
        "Qtd. Auxiliares": qtd_auxiliares,
        "Total Colaboradores": qtd_total_colaboradores,
        "Duração (Horas)": duracao_horas,
        "Homem-Hora (H/H)": homem_hora
    }


def carregar_logo_pdf():
    """Localiza e prepara a imagem da pasta assets para o canto superior direito do PDF."""
    pastas_assets = [
        obter_caminho_recurso("assets"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets"),
    ]
    caminho_img = None
    for pasta in pastas_assets:
        if not os.path.isdir(pasta):
            continue
        # Prioriza PNG com transparência, depois JPG/JPEG
        for nome in ("image1.png", "image1.jpg", "image1.jpeg"):
            candidato = os.path.join(pasta, nome)
            if os.path.exists(candidato):
                caminho_img = candidato
                break
        if caminho_img:
            break
        # Caso a imagem tenha outro nome, pega a primeira imagem encontrada na pasta assets
        for arq in sorted(os.listdir(pasta)):
            if arq.lower().endswith((".png", ".jpg", ".jpeg")):
                caminho_img = os.path.join(pasta, arq)
                break
        if caminho_img:
            break

    if not caminho_img:
        return None

    try:
        with PILImage.open(caminho_img) as img:
            img = img.convert("RGBA")
            # Remove apenas margens 100% transparentes, se existirem
            bbox = img.getbbox()
            if bbox:
                img = img.crop(bbox)

            img.thumbnail((320, 320), PILImage.LANCZOS)
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            buf.seek(0)

            larg_px, alt_px = img.size
            altura_max = 18 * mm
            largura_max = 45 * mm
            escala = min(largura_max / larg_px, altura_max / alt_px)
            return RLImage(buf, width=larg_px * escala, height=alt_px * escala)
    except Exception as e:
        print(f"Aviso: não foi possível carregar a imagem do cabeçalho: {e}")
        return None


def gerar_relatorio_pdf(df_final, caminho_pdf, resumo):
    """Gera o relatório formatado em PDF (A4 paisagem) para leitura e auditoria."""
    doc = SimpleDocTemplate(
        caminho_pdf,
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
    )

    estilos = getSampleStyleSheet()
    estilo_titulo = ParagraphStyle(
        "TituloRelatorio",
        parent=estilos["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=13,
        textColor=colors.HexColor("#315b2d"),
        spaceAfter=4,
    )
    estilo_subtitulo = ParagraphStyle(
        "SubtituloRelatorio",
        parent=estilos["Normal"],
        fontName="Helvetica",
        fontSize=8.5,
        textColor=colors.HexColor("#333333"),
        spaceAfter=8,
    )
    estilo_cabecalho = ParagraphStyle(
        "CabecalhoTabela",
        parent=estilos["Normal"],
        fontName="Helvetica-Bold",
        fontSize=7,
        leading=8.5,
        textColor=colors.white,
        alignment=1,
    )
    estilo_celula = ParagraphStyle(
        "CelulaTabela",
        parent=estilos["Normal"],
        fontName="Helvetica",
        fontSize=6.8,
        leading=8.2,
        textColor=colors.black,
    )
    estilo_celula_centro = ParagraphStyle(
        "CelulaTabelaCentro",
        parent=estilo_celula,
        alignment=1,
    )
    estilo_total = ParagraphStyle(
        "CelulaTotal",
        parent=estilo_celula,
        fontName="Helvetica-Bold",
    )
    estilo_total_centro = ParagraphStyle(
        "CelulaTotalCentro",
        parent=estilo_total,
        alignment=1,
    )

    elementos = []
    data_geracao = datetime.now().strftime("%d/%m/%Y %H:%M")
    paragrafo_titulo = Paragraph("Relatório de Homem-Hora e Colaboradores — PTs", estilo_titulo)
    paragrafo_subtitulo = Paragraph(
        f"Gerado em: {data_geracao} &nbsp;|&nbsp; "
        f"Total de PTs: <b>{resumo['total_pts']}</b> &nbsp;|&nbsp; "
        f"Colaboradores: <b>{resumo['total_colaboradores']}</b> "
        f"({resumo['total_executantes']} exec. + {resumo['total_auxiliares']} aux.) &nbsp;|&nbsp; "
        f"Horas: <b>{resumo['total_horas']:.1f}h</b> &nbsp;|&nbsp; "
        f"H/H Acumulado: <b>{resumo['total_hh']:.1f}</b>",
        estilo_subtitulo,
    )

    logo_pdf = carregar_logo_pdf()
    if logo_pdf is not None:
        tabela_topo = Table(
            [[[paragrafo_titulo, paragrafo_subtitulo], logo_pdf]],
            colWidths=[230 * mm, 47 * mm],
        )
        tabela_topo.setStyle(TableStyle([
            ("VALIGN", (0, 0), (0, 0), "MIDDLE"),
            ("VALIGN", (1, 0), (1, 0), "TOP"),
            ("ALIGN", (1, 0), (1, 0), "RIGHT"),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
            ("TOPPADDING", (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ]))
        elementos.append(tabela_topo)
    else:
        elementos.append(paragrafo_titulo)
        elementos.append(paragrafo_subtitulo)

    elementos.append(Spacer(1, 3 * mm))

    colunas_config = [
        ("Arquivo", "Arquivo", 24 * mm, False),
        ("ID PTe", "ID PTe", 14 * mm, True),
        ("Local", "Local", 22 * mm, False),
        ("Atividade", "Atividade", 48 * mm, False),
        ("Data Início", "Início", 16 * mm, True),
        ("Data Fim", "Fim", 16 * mm, True),
        ("Executantes", "Executantes", 41 * mm, False),
        ("Qtd. Executantes", "Qtd. Exec.", 11 * mm, True),
        ("Auxiliares", "Auxiliares", 33 * mm, False),
        ("Qtd. Auxiliares", "Qtd. Aux.", 11 * mm, True),
        ("Total Colaboradores", "Total Colab.", 13 * mm, True),
        ("Duração (Horas)", "Horas", 13 * mm, True),
        ("Homem-Hora (H/H)", "H/H", 15 * mm, True),
    ]

    dados_tabela = [
        [Paragraph(xml_escape(titulo), estilo_cabecalho) for _, titulo, _, _ in colunas_config]
    ]

    ultima_linha_idx = len(df_final) - 1
    for idx, row in df_final.iterrows():
        eh_total = idx == ultima_linha_idx
        linha_pdf = []
        for col_df, _, _, centralizar in colunas_config:
            valor = row.get(col_df, "-")
            if isinstance(valor, float):
                texto = f"{valor:.1f}"
            else:
                texto = str(valor) if pd.notna(valor) else "-"
            if eh_total:
                st = estilo_total_centro if centralizar else estilo_total
            else:
                st = estilo_celula_centro if centralizar else estilo_celula
            linha_pdf.append(Paragraph(xml_escape(texto), st))
        dados_tabela.append(linha_pdf)

    larguras = [largura for _, _, largura, _ in colunas_config]
    tabela = Table(dados_tabela, colWidths=larguras, repeatRows=1)

    estilo_tabela = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#315b2d")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#bdbdbd")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#f4f7f4")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#dce6dc")),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ])
    tabela.setStyle(estilo_tabela)
    elementos.append(tabela)

    doc.build(elementos)


class AplicativoPT:
    def __init__(self, root):
        self.root = root
        cor_fundo = "#315b2d"

        # Aplica o ícone da janela
        caminho_icone = obter_caminho_recurso("Security.ico")
        if os.path.exists(caminho_icone):
            try:
                self.root.iconbitmap(caminho_icone)
            except Exception as e:
                print(f"Erro ao carregar o ícone: {e}")

        self.root.title("Extrator de Homem-Hora de PTs")
        self.root.geometry("470x285")
        self.root.config(bg=cor_fundo)
        self.root.resizable(False, False)

        # Estilo ttk
        self.style = ttk.Style()
        self.style.theme_use('clam')
        self.style.configure('TFrame', background=cor_fundo)
        self.style.configure('TLabel', background=cor_fundo, foreground='white')
        self.style.configure(
            'TCheckbutton',
            background=cor_fundo,
            foreground='white',
            font=("Arial", 9, "bold")
        )
        self.style.map(
            'TCheckbutton',
            background=[('active', cor_fundo)],
            foreground=[('active', 'white')]
        )

        # Variáveis
        self.caminho_pasta = tk.StringVar()
        self.gerar_pdf = tk.BooleanVar(value=True)
        self.gerar_excel = tk.BooleanVar(value=True)

        # Layout
        frame = ttk.Frame(root, padding="20", style='TFrame')
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frame,
            text="Selecione a pasta onde estão as PTs em PDF:",
            font=("Arial", 10, "bold")
        ).pack(anchor=tk.W, pady=(0, 5))

        e_frame = ttk.Frame(frame, style='TFrame')
        e_frame.pack(fill=tk.X, pady=(0, 12))

        ttk.Entry(e_frame, textvariable=self.caminho_pasta, width=45).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5)
        )
        ttk.Button(e_frame, text="Procurar...", command=self.selecionar_pasta).pack(side=tk.RIGHT)

        ttk.Label(
            frame,
            text="Formatos do relatório:",
            font=("Arial", 9, "bold")
        ).pack(anchor=tk.W, pady=(0, 4))

        fmt_frame = ttk.Frame(frame, style='TFrame')
        fmt_frame.pack(fill=tk.X, pady=(0, 12))

        ttk.Checkbutton(
            fmt_frame,
            text="PDF (.pdf)",
            variable=self.gerar_pdf,
            style='TCheckbutton'
        ).pack(side=tk.LEFT, padx=(0, 20))

        ttk.Checkbutton(
            fmt_frame,
            text="Excel (.xlsx)",
            variable=self.gerar_excel,
            style='TCheckbutton'
        ).pack(side=tk.LEFT)

        self.btn_processar = ttk.Button(frame, text="Gerar Relatório", command=self.processar)
        self.btn_processar.pack(pady=8, fill=tk.X)

        self.lbl_status = ttk.Label(
            frame,
            text="Status: Aguardando seleção da pasta.",
            font=("Arial", 9, "italic")
        )
        self.lbl_status.pack(anchor=tk.W, pady=(8, 0))

    def selecionar_pasta(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta com as PTs")
        if pasta:
            self.caminho_pasta.set(pasta)

    def processar(self):
        pasta = self.caminho_pasta.get()
        if not pasta or not os.path.exists(pasta):
            messagebox.showwarning("Aviso", "Por favor, selecione uma pasta válida!")
            return

        salvar_pdf = self.gerar_pdf.get()
        salvar_excel = self.gerar_excel.get()
        if not salvar_pdf and not salvar_excel:
            messagebox.showwarning("Aviso", "Selecione pelo menos um formato (PDF ou Excel)!")
            return

        arquivos = [
            f for f in os.listdir(pasta)
            if f.lower().endswith('.pdf') and f.lower().startswith('pt')
        ]
        if not arquivos:
            messagebox.showinfo(
                "Informação",
                "Nenhum arquivo PDF iniciado com 'PT' foi encontrado na pasta selecionada."
            )
            return

        if salvar_pdf and salvar_excel:
            arquivo_base = filedialog.asksaveasfilename(
                title="Escolha a pasta e o nome base do relatório (serão salvos .pdf e .xlsx)",
                initialfile="relatorio_homem_hora",
                filetypes=[("Relatório (PDF e Excel)", "*.*")]
            )
            if not arquivo_base:
                return
            caminho_sem_ext, _ = os.path.splitext(arquivo_base)
            caminho_pdf = caminho_sem_ext + ".pdf"
            caminho_excel = caminho_sem_ext + ".xlsx"
        elif salvar_pdf:
            caminho_pdf = filedialog.asksaveasfilename(
                title="Salvar relatório PDF como",
                defaultextension=".pdf",
                filetypes=[("Arquivo PDF", "*.pdf")],
                initialfile="relatorio_homem_hora.pdf"
            )
            if not caminho_pdf:
                return
            caminho_excel = None
        else:
            caminho_excel = filedialog.asksaveasfilename(
                title="Salvar relatório Excel como",
                defaultextension=".xlsx",
                filetypes=[("Arquivo Excel", "*.xlsx")],
                initialfile="relatorio_homem_hora.xlsx"
            )
            if not caminho_excel:
                return
            caminho_pdf = None

        self.lbl_status.config(text=f"Processando {len(arquivos)} arquivo(s)... Aguarde.")
        self.root.update()

        dados_processados = []
        for arq in arquivos:
            caminho = os.path.join(pasta, arq)
            try:
                res = extrair_dados_pt_nestle(caminho)
                # Condição AND: arquivo iniciado com "PT" E contendo ID da PTe válido
                if res.get("ID PTe") and res["ID PTe"] != "N/A":
                    dados_processados.append(res)
            except Exception as e:
                print(f"Erro no arquivo {arq}: {e}")

        if dados_processados:
            def _parse_data_ordenacao(valor):
                try:
                    return datetime.strptime(str(valor), "%d/%m/%Y").date()
                except ValueError:
                    return date.max

            def _chave_ordenacao(item):
                id_str = str(item.get("ID PTe", ""))
                id_num = int(id_str) if id_str.isdigit() else 0
                return (
                    _parse_data_ordenacao(item.get("Data Início", "")),
                    _parse_data_ordenacao(item.get("Data Fim", "")),
                    id_num,
                    str(item.get("Arquivo", "")).lower(),
                )

            dados_processados.sort(key=_chave_ordenacao)
            df = pd.DataFrame(dados_processados)

            # Cálculo dos Totalizadores
            total_horas = df["Duração (Horas)"].sum()
            total_hh = df["Homem-Hora (H/H)"].sum()
            total_executantes = df["Qtd. Executantes"].sum()
            total_auxiliares = df["Qtd. Auxiliares"].sum()
            total_colaboradores = df["Total Colaboradores"].sum()
            dias_trabalhados_estimados = round(total_horas / 8.8, 1) if total_horas > 0 else 0

            # Linha de fechamento
            linha_total = {
                "Arquivo": "TOTAL GERAL",
                "ID PTe": "-",
                "Local": "-",
                "Atividade": f"Total de Dias Úteis Estimados: ~{dias_trabalhados_estimados} dias",
                "Data Início": "-",
                "Data Fim": "-",
                "Executantes": "-",
                "Qtd. Executantes": total_executantes,
                "Auxiliares": "-",
                "Qtd. Auxiliares": total_auxiliares,
                "Total Colaboradores": total_colaboradores,
                "Duração (Horas)": total_horas,
                "Homem-Hora (H/H)": total_hh
            }

            df_final = pd.concat([df, pd.DataFrame([linha_total])], ignore_index=True)

            arquivos_gerados = []
            try:
                if caminho_excel:
                    df_final.to_excel(caminho_excel, index=False)
                    arquivos_gerados.append(f"• Excel: {caminho_excel}")

                if caminho_pdf:
                    resumo_pdf = {
                        "total_pts": len(dados_processados),
                        "total_colaboradores": int(total_colaboradores),
                        "total_executantes": int(total_executantes),
                        "total_auxiliares": int(total_auxiliares),
                        "total_horas": float(total_horas),
                        "total_hh": float(total_hh),
                    }
                    gerar_relatorio_pdf(df_final, caminho_pdf, resumo_pdf)
                    arquivos_gerados.append(f"• PDF: {caminho_pdf}")
            except Exception as e:
                self.lbl_status.config(text="Erro ao salvar o relatório.")
                messagebox.showerror("Erro ao Salvar", f"Não foi possível salvar o arquivo:\n{e}")
                return

            lista_salvos = "\n".join(arquivos_gerados)
            mensagem_sucesso = (
                f"Relatório gerado com sucesso!\n\n"
                f"• Total de PTs: {len(dados_processados)}\n"
                f"• Total de Colaboradores: {total_colaboradores} ({total_executantes} executantes + {total_auxiliares} auxiliares)\n"
                f"• Total de Horas: {total_horas:.1f} hrs\n"
                f"• Dias Trabalhados (Estimados): ~{dias_trabalhados_estimados} dias\n"
                f"• Homem-Hora Acumulado (H/H): {total_hh:.1f}\n\n"
                f"Arquivos salvos:\n{lista_salvos}"
            )

            self.lbl_status.config(text="Processamento concluído com sucesso!")
            messagebox.showinfo("Resumo do Fechamento", mensagem_sucesso)
        else:
            self.lbl_status.config(text="Nenhuma PT válida encontrada.")
            messagebox.showinfo(
                "Informação",
                "Nenhuma PT válida foi encontrada (o arquivo deve começar com 'PT' e conter 'ID da PTe')."
            )


if __name__ == "__main__":
    root = tk.Tk()
    app = AplicativoPT(root)
    root.mainloop()