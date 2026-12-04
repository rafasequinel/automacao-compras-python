from fpdf import FPDF
import os
from datetime import datetime

def gerar_relatorio_compras(id_cotacao, itens, resultados_cache, formatar_real_func, nome_cotacao="Sem Nome", obs_livre="", motivos_flegados=""):
    pdf = FPDF()
    pdf.add_page()
    
    # --- CABEÇALHO ---
    pdf.set_font("Arial", 'B', 16)
    pdf.cell(190, 10, "SOHOME CENTURY - MAPA DE COTAÇÃO", ln=True, align='C')
    
    pdf.set_font("Arial", 'B', 12)
    pdf.set_text_color(100, 100, 100)
    pdf.cell(190, 8, f"COTAÇÃO: {nome_cotacao.upper()}", ln=True, align='C')
    
    pdf.set_font("Arial", '', 10)
    data_atual = datetime.now().strftime("%d/%m/%Y %H:%M")
    pdf.cell(190, 7, f"ID: #{id_cotacao:03d} | Gerado em: {data_atual}", ln=True, align='C')
    pdf.ln(10)

    # --- TABELA DE ITENS ---
    pdf.set_fill_color(52, 58, 64); pdf.set_text_color(255, 255, 255); pdf.set_font("Arial", 'B', 8)
    nome_fA = str(resultados_cache["A"]["nome"])[:12]
    nome_fB = str(resultados_cache["B"]["nome"])[:12]
    nome_fC = str(resultados_cache["C"]["nome"])[:12]
    
    headers = ["Item", "Qtd", "UOM", nome_fA, nome_fB, nome_fC]
    cols = [60, 15, 15, 33, 33, 33]
    for i, h in enumerate(headers): pdf.cell(cols[i], 8, h, 1, 0, 'C', fill=True)
    pdf.ln()

    pdf.set_text_color(0, 0, 0); pdf.set_font("Arial", '', 8)
    for idx, item in enumerate(itens):
        fill = (idx % 2 != 0)
        pdf.set_fill_color(245, 245, 245) if fill else pdf.set_fill_color(255, 255, 255)
        pdf.cell(60, 7, item["desc"][:35], 1, 0, 'L', fill=True)
        pdf.cell(15, 7, str(item["qtd"]), 1, 0, 'C', fill=True)
        pdf.cell(15, 7, item["uom"], 1, 0, 'C', fill=True)
        for f in ["A", "B", "C"]:
            v = resultados_cache[f]["subtotais"][idx]
            pdf.cell(33, 7, formatar_real_func(v), 1, 0 if f != "C" else 1, 'R', fill=True)

    # --- NOVA LINHA DE TOTAIS ---
    pdf.set_font("Arial", 'B', 8)
    pdf.set_fill_color(230, 230, 230) # Cinza claro para destacar
    pdf.cell(90, 8, "VALOR TOTAL DA COTAÇÃO", 1, 0, 'R', fill=True)
    for f in ["A", "B", "C"]:
        total_f = resultados_cache[f]["total"]
        pdf.cell(33, 8, formatar_real_func(total_f), 1, 0 if f != "C" else 1, 'R', fill=True)

    # --- SAVING ---
    pdf.ln(10); totais = [resultados_cache[f]['total'] for f in ["A", "B", "C"] if resultados_cache[f]['total'] > 0]
    if totais:
        saving = max(totais) - min(totais)
        pdf.set_font("Arial", 'B', 11); pdf.set_text_color(40, 167, 69)
        pdf.cell(190, 10, f"ECONOMIA GERADA (SAVING): {formatar_real_func(saving)}", ln=True)

    # --- JUSTIFICATIVAS E OBSERVAÇÕES ---
    if motivos_flegados:
        pdf.ln(5); pdf.set_font("Arial", 'B', 10); pdf.set_text_color(33, 37, 41)
        pdf.cell(190, 8, "CRITÉRIOS DE SELEÇÃO:", ln=True)
        pdf.set_font("Arial", '', 10)
        pdf.multi_cell(190, 6, f"Motivos: {motivos_flegados}")

    if obs_livre.strip():
        pdf.ln(2); pdf.set_font("Arial", 'B', 10)
        pdf.cell(190, 8, "OBSERVAÇÕES ADICIONAIS:", ln=True)
        pdf.set_font("Arial", '', 10)
        pdf.multi_cell(190, 5, obs_livre)

    # --- ASSINATURAS ---
    pdf.ln(15); y = pdf.get_y(); pdf.line(10, y, 80, y); pdf.line(120, y, 190, y)
    pdf.set_y(y + 2); pdf.cell(70, 5, "Comprador", 0, 0, 'C'); pdf.set_x(120); pdf.cell(70, 5, "Coordenador", 0, 1, 'C')

    nome_limpo = "".join([c for c in nome_cotacao if c.isalnum() or c in (' ', '_', '-')]).strip()
    pdf.output(f"{nome_limpo}.pdf")
    try: os.startfile(f"{nome_limpo}.pdf")
    except: pass