import pandas as pd
from datetime import datetime
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import re
import os

csv_path = r"C:\Users\arthur.lider\Desktop\AUTPONTO\relatorio11.CSV"
modelo_path = r"C:\Users\arthur.lider\Desktop\AUTPONTO\RT 6323 - JFA ELETRONICOS - FEV 2026.docx"
saida_dir = r"C:\Users\arthur.lider\Desktop\AUTPONTO\saidas"

os.makedirs(saida_dir, exist_ok=True)

# ----------------------------------------------------------
# Converte tempos para minutos
# ----------------------------------------------------------
def hora_para_minutos(hora_str):
    if not isinstance(hora_str, str):
        return 0

    hora_str = hora_str.strip().lower()

    if any(x in hora_str for x in ["falta", "folga", "feriado", "instalado", "ponto"]):
        return 0

    m = re.search(r"(\d{1,2})[:h](\d{2})", hora_str)
    if m:
        h, m = m.groups()
        return int(h) * 60 + int(m)
    return 0


# ----------------------------------------------------------
# Preencher cabeçalho — VERSÃO FINAL CORRETA
# ----------------------------------------------------------
def preencher_cabecalho(doc, nome, matricula, departamento):

    for p in doc.paragraphs:

        texto = p.text.upper().replace(" ", "")

        # Detecta exatamente o parágrafo de cabeçalho
        if ("NOME:" in texto) and ("INFOPEN:" in texto) and ("LOCALIZAÇÃO:" in texto or "LOCALIZACAO:" in texto):

            linha1 = f"NOME: {nome}   INFOPEN:{matricula}"
            linha2 = f"LOCALIZAÇÃO: {departamento}"
            linha3 = "ATIVIDADE: JFA ELETRONICOS"
            

            for run in list(p.runs):
                run.text = ""

            p.add_run(linha1 + "\n" + linha2)
            return  # impede duplicações

        # Mês de referência
        if "MÊSDEREFERÊNCIA" in texto or "MESDEREFERENCIA" in texto:
            for run in list(p.runs):
                run.text = ""
            p.add_run("MÊS DE REFERÊNCIA: FEVEREIRO/2026")
            continue


# ----------------------------------------------------------
# Centralizar tabela + fonte Arial 8
# ----------------------------------------------------------
def centralizar_tabela(tabela):
    for row in tabela.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()

            jc = tcPr.find(qn("w:jc"))
            if jc is None:
                jc = OxmlElement("w:jc")
                tcPr.append(jc)
            jc.set(qn("w:val"), "center")

            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    run.font.name = "Arial"
                    run.font.size = Pt(8)


# ----------------------------------------------------------
# PROCESSAMENTO DO FUNCIONÁRIO
# ----------------------------------------------------------
def processar_funcionario(nome, df_func):
    print(f"\nPROCESSANDO: {nome}")

    dias_validos = []
    minutos_dias = []
    batidas = [("Entrada 1", "Saída 1"), ("Entrada 2", "Saída 2")]

    matricula = str(df_func["Número de matrícula"].iloc[0]).strip()
    departamento = str(df_func["Nome do departamento"].iloc[0]).strip()

    for _, row in df_func.iterrows():
        dia_str = row["Dia"]
        justificativa = str(row.get("Justificativas", "")).strip()

        total_min = 0

        if justificativa and justificativa.lower() not in ["nan", "none", ""]:
            total_min = 420
        else:
            for e, s in batidas:
                ent = hora_para_minutos(str(row.get(e, "")))
                sai = hora_para_minutos(str(row.get(s, "")))
                if sai > ent:
                    total_min += (sai - ent)

        if total_min > 0:
            dias_validos.append(dia_str)
            minutos_dias.append(total_min)

    if not dias_validos:
        print("Nenhum dia útil.")
        return

    horas_por_dia = []
    saldo_minutos = 0

    for total_min in minutos_dias:
        horas = total_min // 60
        minutos = total_min % 60

        if horas >= 7:
            horas_por_dia.append(7)
            saldo_minutos += (total_min - 420)
        else:
            horas_por_dia.append(horas)
            saldo_minutos += minutos

    saldo_horas = saldo_minutos // 60
    resto = saldo_minutos % 60

    if resto >= 20:
        saldo_horas += 1

    idx = 0
    while saldo_horas > 0:

        if horas_por_dia[idx] < 7:
            horas_por_dia[idx] += 1
            saldo_horas -= 1

        idx += 1
        if idx >= len(horas_por_dia):
            idx = 0

        if all(h == 7 for h in horas_por_dia):
            break

    ativ1, ativ2 = [], []

    for h in horas_por_dia:
        if h <= 1:
            ativ1.append(1)
            ativ2.append(0)
        else:
            a1 = h // 2
            a2 = h - a1
            ativ1.append(a1)
            ativ2.append(a2)

    total_horas_real = sum(horas_por_dia)

    doc = Document(modelo_path)

    tabela = doc.tables[0]
    tabela_soma = doc.tables[1]

    preencher_cabecalho(doc, nome, matricula, departamento)

    mapa = {}
    for idx, row in enumerate(tabela.rows):
        d = re.findall(r"\d{1,2}", row.cells[0].text.strip())
        if d:
            mapa[int(d[0])] = idx

    for i, dia_str in enumerate(dias_validos):
        dia = int(dia_str.split("/")[0])

        if dia not in mapa:
            continue

        row = tabela.rows[mapa[dia]]
        cel = row.cells

        if any(x in cel[1].text.upper() for x in ["SAB", "DOM"]):
            continue

        cel[1].text = "6323"
        cel[2].text = str(ativ1[i])
        cel[3].text = "6323"
        cel[4].text = str(ativ2[i])
        cel[5].text = str(horas_por_dia[i])

    tabela_soma.rows[0].cells[0].text = f"SOMA HORA TOTAL: {total_horas_real}"

    centralizar_tabela(tabela)
    centralizar_tabela(tabela_soma)

    saida_path = os.path.join(
        saida_dir,
        f"RT_6323_{nome.replace(' ', '_').upper()}_FEV_2026.docx"
    )
    doc.save(saida_path)

    print(f"GERADO: {saida_path}")


# ----------------------------------------------------------
# EXECUÇÃO
# ----------------------------------------------------------
df = pd.read_csv(csv_path, sep=";", encoding="utf-8", dtype=str)

for nome, grupo in df.groupby("Nome do funcionário"):
    processar_funcionario(nome, grupo)

print("\nFINALIZADO.")
