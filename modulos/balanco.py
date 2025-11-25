import os
import pandas as pd
import numpy as np
from datetime import datetime

from reportlab.lib.pagesizes import landscape, A4
from reportlab.pdfgen import canvas

from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

try:
    pdfmetrics.registerFont(TTFont("Helvetica-Bold", "Helvetica-Bold.ttf"))
except:
    pass

def formatar_brasileiro_sem_decimais(valor):
    try:
        v = float(valor)
    except Exception:
        return ""
    negativo = v < 0
    v = abs(v)
    s = f"{v:,.0f}"
    s = s.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"({s})" if negativo else s

def _fit_text(c, text, max_width, fontname="Helvetica", fontsize=10):
    if text is None:
        return ""
    text = str(text)
    if c.stringWidth(text, fontname, fontsize) <= max_width:
        return text
    ellipsis = "..."
    for length in range(len(text) - 1, 0, -1):
        candidate = text[:length].rstrip() + ellipsis
        if c.stringWidth(candidate, fontname, fontsize) <= max_width:
            return candidate
    return ellipsis

def aplicar_sinal_por_grupo(conta, saldo, natureza):
    nat = str(natureza).strip().upper() if natureza is not None else ""
    grupo = str(conta).strip()[0] if conta else ""
    if grupo == "1":
        return saldo if nat == "D" else -saldo
    if grupo in ("2", "3"):
        return saldo if nat == "C" else -saldo
    return saldo

def desenhar_titulo(pdf, titulo, x, y):
    pdf.setFont("Helvetica-Bold", 9)
    pdf.drawString(x, y, titulo)
    pdf.setFont("Helvetica", 10)


def _draw_header(pdf, largura, altura, nome_empresa, cnpj_empresa, header_size, caminho_logo=None):
    y = altura - 70
    
   
    if caminho_logo and os.path.exists(caminho_logo):
        logo_altura = 80
        logo_largura = 80
        x_logo = 40
        pdf.drawImage(caminho_logo, x_logo, y - logo_altura + 30, width=logo_largura, height=logo_altura, preserveAspectRatio=True, mask='auto')
    
    pdf.setFont("Helvetica-Bold", header_size)
    pdf.drawCentredString(largura / 2, y, "BALANÇO PATRIMONIAL CONSOLIDADO")
    y -= header_size + 6
    pdf.drawCentredString(largura / 2, y, nome_empresa)
    y -= header_size + 6
    pdf.drawCentredString(largura / 2, y, cnpj_empresa)
    y -= 44
    return y

def gerar_balanco(caminho_excel, caminho_saida, caminho_logo=None):
    df_raw = pd.read_excel(caminho_excel, header=None)
    nome_empresa = str(df_raw.iloc[0, 0]).strip() if not pd.isna(df_raw.iloc[0, 0]) else ""
    cnpj_empresa = str(df_raw.iloc[1, 0]).strip() if not pd.isna(df_raw.iloc[1, 0]) else ""

    valor_d1 = df_raw.iloc[0, 3]
    try:
        findo_em = pd.to_datetime(valor_d1).strftime("%d/%m/%Y")
    except:
        findo_em = str(valor_d1)

    try:
        ano1 = str(int(float(df_raw.iloc[2, 4])))
    except:
        ano1 = str(df_raw.iloc[2, 4]) if not pd.isna(df_raw.iloc[2, 4]) else ""
    try:
        ano2 = str(int(float(df_raw.iloc[2, 2])))
    except:
        ano2 = str(df_raw.iloc[2, 2]) if not pd.isna(df_raw.iloc[2, 2]) else ""

    df = pd.read_excel(caminho_excel, header=2)
    df.columns = [str(c).strip() for c in df.columns]

    if df.shape[1] < 6:
        raise ValueError("Planilha deve ter pelo menos 6 colunas.")

    df = df.copy()
    df["conta"] = df.iloc[:, 0].astype(str).str.strip()
    df["descricao"] = df.iloc[:, 1].astype(str).str.strip()
    df["saldo_ano1"] = pd.to_numeric(df.iloc[:, 2], errors="coerce").fillna(0.0)
    df["nat_ano1"] = df.iloc[:, 3].astype(str).str.strip().str.upper()
    df["saldo_ano2"] = pd.to_numeric(df.iloc[:, 4], errors="coerce").fillna(0.0)
    df["nat_ano2"] = df.iloc[:, 5].astype(str).str.strip().str.upper()

    df["ano1_ajustado"] = df.apply(lambda r: aplicar_sinal_por_grupo(r["conta"], r["saldo_ano1"], r["nat_ano1"]), axis=1)
    df["ano2_ajustado"] = df.apply(lambda r: aplicar_sinal_por_grupo(r["conta"], r["saldo_ano2"], r["nat_ano2"]), axis=1)

    ac = df[df["conta"].str.startswith("1.1", na=False)].reset_index(drop=True)
    anc = df[df["conta"].str.startswith("1.2", na=False)].reset_index(drop=True)
    pc = df[df["conta"].str.startswith("2.1", na=False)].reset_index(drop=True)
    pnc = df[df["conta"].str.startswith("2.2", na=False)].reset_index(drop=True)
    pl = df[df["conta"].str.startswith("3.1", na=False)].reset_index(drop=True)

    total_ac_ano1 = ac["ano1_ajustado"].sum()
    total_ac_ano2 = ac["ano2_ajustado"].sum()
    total_anc_ano1 = anc["ano1_ajustado"].sum()
    total_anc_ano2 = anc["ano2_ajustado"].sum()
    total_pc_ano1 = pc["ano1_ajustado"].sum()
    total_pc_ano2 = pc["ano2_ajustado"].sum()
    total_pnc_ano1 = pnc["ano1_ajustado"].sum()
    total_pnc_ano2 = pnc["ano2_ajustado"].sum()
    total_pl_ano1 = pl["ano1_ajustado"].sum()
    total_pl_ano2 = pl["ano2_ajustado"].sum()

    total_ativo_ano1 = total_ac_ano1 + total_anc_ano1
    total_ativo_ano2 = total_ac_ano2 + total_anc_ano2
    total_passivo_pl_ano1 = total_pc_ano1 + total_pnc_ano1 + total_pl_ano1
    total_passivo_pl_ano2 = total_pc_ano2 + total_pnc_ano2 + total_pl_ano2

    if not os.path.exists(caminho_saida):
        os.makedirs(caminho_saida)

    pdf_path = os.path.join(caminho_saida, "Balanco_Patrimonial.pdf")
    pdf = canvas.Canvas(pdf_path, pagesize=landscape(A4))
    largura, altura = landscape(A4)

    margem = 40
    mid = largura / 2

    left_x0 = margem
    right_x0 = mid + 20
    left_x1 = mid - 20
    right_x1 = largura - margem

    left_val1_x = left_x1 - 20
    left_val2_x = left_val1_x - 90
    left_desc_w = left_val2_x - left_x0 - 10

    right_val1_x = right_x1 - 20
    right_val2_x = right_val1_x - 90
    right_desc_w = right_val2_x - right_x0 - 10

    header_size = 11
    y = _draw_header(pdf, largura, altura, nome_empresa, cnpj_empresa, header_size, caminho_logo=caminho_logo)

 
    pdf.setFont("Helvetica", 10)
    pdf.drawString(margem, y + 28, f"Findo em {findo_em}")
    pdf.setFont("Helvetica", 9)
    pdf.drawString(margem, y + 16, "Em R$")

  
    pdf.setLineWidth(0.8)
    pdf.line(margem, y + 13, largura - (margem + 18), y + 13)

    
    pdf.setFont("Helvetica-Bold", 10)
    pdf.drawString(left_x0, y - 12, "ATIVO")
    pdf.drawString(right_x0, y - 12, "PASSIVO")

    y_conteudo = y - 12
    pdf.setFont("Helvetica-Bold", 10)
    pdf.drawRightString(left_val1_x, y_conteudo, ano2)
    pdf.drawRightString(left_val2_x, y_conteudo, ano1)
    pdf.drawRightString(right_val1_x, y_conteudo, ano2)
    pdf.drawRightString(right_val2_x, y_conteudo, ano1)

    linha_y = y_conteudo - 2
    linha_espessura = 0.8
    pdf.setLineWidth(linha_espessura)

    pdf.line(left_val2_x - 60, linha_y, left_val2_x, linha_y)
    pdf.line(left_val1_x - 60, linha_y, left_val1_x, linha_y)

    pdf.line(right_val2_x - 60, linha_y, right_val2_x, linha_y)
    pdf.line(right_val1_x - 60, linha_y, right_val1_x, linha_y)

    line_height = 14
    y_conteudo -= 32

    def desenhar_area(titulo, df_area, desc_x, desc_w, val1_x, val2_x,
                      y_start, total_label=None, total_val1=None, total_val2=None):

        y_pos = y_start
        desenhar_titulo(pdf, titulo, desc_x, y_pos)
        y_pos -= 16

        for _, row in df_area.iterrows():
            pdf.setFont("Helvetica", 10)
            desc = _fit_text(pdf, row["descricao"], desc_w)
            pdf.drawString(desc_x, y_pos, desc)
            pdf.drawRightString(val1_x, y_pos, formatar_brasileiro_sem_decimais(row["ano2_ajustado"]))
            pdf.drawRightString(val2_x, y_pos, formatar_brasileiro_sem_decimais(row["ano1_ajustado"]))
            y_pos -= line_height

            if y_pos < 70:
                pdf.showPage()
                y_pos = _draw_header(pdf, largura, altura, nome_empresa, cnpj_empresa, header_size, caminho_logo=caminho_logo)
                y_pos -= 30

        if total_label:
            y_pos -= line_height
            pdf.setFont("Helvetica-Bold", 9)
            pdf.drawString(desc_x, y_pos, total_label)
            pdf.drawRightString(val1_x, y_pos, formatar_brasileiro_sem_decimais(total_val2))
            pdf.drawRightString(val2_x, y_pos, formatar_brasileiro_sem_decimais(total_val1))

            linha_y_total = y_pos - 2
            pdf.setLineWidth(1.2)
            pdf.line(val2_x - 60, linha_y_total, val2_x, linha_y_total)
            pdf.line(val1_x - 60, linha_y_total, val1_x, linha_y_total)
            pdf.setLineWidth(linha_espessura)
            y_pos -= 24

        return y_pos

    y_left = y_conteudo
    y_left = desenhar_area("ATIVO CIRCULANTE", ac, left_x0, left_desc_w, left_val1_x, left_val2_x,
                           y_left, "TOTAL DO AC", total_ac_ano1, total_ac_ano2)
    y_left = desenhar_area("ATIVO NÃO CIRCULANTE", anc, left_x0, left_desc_w, left_val1_x, left_val2_x,
                           y_left, "TOTAL DO ANC", total_anc_ano1, total_anc_ano2)

    y_right = y_conteudo
    y_right = desenhar_area("PASSIVO CIRCULANTE", pc, right_x0, right_desc_w, right_val1_x, right_val2_x,
                            y_right, "TOTAL DO PC", total_pc_ano1, total_pc_ano2)
    y_right = desenhar_area("PASSIVO NÃO CIRCULANTE", pnc, right_x0, right_desc_w, right_val1_x, right_val2_x,
                            y_right, "TOTAL DO PNC", total_pnc_ano1, total_pnc_ano2)
    y_right = desenhar_area("PATRIMÔNIO LÍQUIDO", pl, right_x0, right_desc_w, right_val1_x, right_val2_x,
                            y_right, "TOTAL DO PL", total_pl_ano1, total_pl_ano2)

    y_tot = min(y_left, y_right) - 20
    if y_tot < 60:
        pdf.showPage()
        y_tot = _draw_header(pdf, largura, altura, nome_empresa, cnpj_empresa, header_size, caminho_logo=caminho_logo)
        y_tot -= 20

    y_base = y_tot
    pdf.setFont("Helvetica-Bold", 10)
    pdf.drawString(right_x0, y_base, "TOTAL DO PASSIVO E PATRIMÔNIO")
    y2 = y_base - 14
    pdf.drawString(right_x0, y2, "LÍQUIDO")

    pdf.drawRightString(right_val1_x, y2, formatar_brasileiro_sem_decimais(total_passivo_pl_ano2))
    pdf.drawRightString(right_val2_x, y2, formatar_brasileiro_sem_decimais(total_passivo_pl_ano1))

    pdf.drawString(left_x0, y2, "TOTAL DO ATIVO")
    pdf.drawRightString(left_val1_x, y2, formatar_brasileiro_sem_decimais(total_ativo_ano2))
    pdf.drawRightString(left_val2_x, y2, formatar_brasileiro_sem_decimais(total_ativo_ano1))

    linha_y_final = y2 - 2
    pdf.setLineWidth(1.2)
    pdf.line(left_val2_x - 60, linha_y_final, left_val2_x, linha_y_final)
    pdf.line(left_val1_x - 60, linha_y_final, left_val1_x, linha_y_final)
    pdf.line(right_val2_x - 60, linha_y_final, right_val2_x, linha_y_final)
    pdf.line(right_val1_x - 60, linha_y_final, right_val1_x, linha_y_final)
    pdf.setLineWidth(linha_espessura)

    pdf.save()
    print(f"✅ Balanço Patrimonial Consolidado gerado em: {pdf_path}")
