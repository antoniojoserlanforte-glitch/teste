"""Gera o Painel de Assiduidade e Absenteísmo (Excel, só fórmulas).

Uso:
    python gerar_painel.py <arquivo_importacao.xlsx> <saida.xlsx>

Lê as abas "Importação MM AA" (layout de 10 colunas do espelho de ponto) e a aba
"Cadastro" do arquivo de importação, e monta uma pasta nova em que todo o cálculo
é feito por fórmulas. Nos meses seguintes basta colar a importação na aba Base.
"""
import re
import sys
from datetime import date

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

BASE_ROWS = 4000   # capacidade da aba Base (~12 meses para 11 pessoas)
NCAD = 30          # vagas no Cadastro
NCOMP = 12         # competências na série histórica
NMED = 60          # linhas da aba Medidas
LAYOUT = ["Nome da Origem", "Data", "H. trab.", "Previsto", "Column4",
          "Realizado", "Column6", "Justificativa", "Atraso", "HE totais"]

# Identidade SECLIEN (skill visual-web-seclien) + paleta validada (skill dataviz)
AZUL_ESC, AZUL, GELO, LINHA, TXT2 = "0F2257", "1B3A8C", "EAF4FB", "D6DEE8", "4B5563"
OK, OK_F, CRIT, CRIT_F = "1E6B45", "E6F4EC", "B42318", "FDECEA"
SERIES = ["257DE0", "F47230", "00B894"]
FONT = "Arial"

f_txt = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_input = Font(name=FONT, size=10, color="0000FF")
fill_head = PatternFill("solid", fgColor=AZUL_ESC)
fill_calc_head = PatternFill("solid", fgColor=AZUL)
fill_input = PatternFill("solid", fgColor="FFF2CC")
fill_gelo = PatternFill("solid", fgColor=GELO)
thin = Side(style="thin", color=LINHA)
box = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
HM = "[h]:mm"


def t(ref, p):
    """Texto 'hh:mm' na posição p de ref -> fração de dia (independe do idioma do Excel)."""
    return f"((MID({ref},{p},2)*60+MID({ref},{p + 3},2))/1440)"


def header(ws, row, titles, fill=fill_head, widths=None):
    for i, h in enumerate(titles, 1):
        c = ws.cell(row, i, h)
        c.font, c.fill, c.alignment, c.border = f_head, fill, center, box
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[L(i)].width = w


def ler_importacao(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    linhas = []
    for ws in wb:
        cab = [c.value for c in ws[1]][:10]
        if not ws.title.startswith("Importação") or cab != LAYOUT:
            continue
        for r in ws.iter_rows(min_row=2, max_col=10, values_only=True):
            if r[1] and re.match(r"\d\d/\d\d/\d\d", str(r[1])):  # ignora linhas de total
                linhas.append(r)
    linhas.sort(key=lambda r: (r[0], r[1][6:8] + r[1][3:5] + r[1][0:2]))

    cad = {}
    if "Cadastro" in wb.sheetnames:
        for r in wb["Cadastro"].iter_rows(min_row=2, max_col=3, values_only=True):
            if r[0]:
                cad[int(r[0])] = [int(r[0]), r[1], r[2]]
    nomes_bonus = {}
    if "Bonus" in wb.sheetnames:
        for r in wb["Bonus"].iter_rows(min_row=2, max_col=2, values_only=True):
            if isinstance(r[0], int):
                nomes_bonus[r[0]] = r[1]
    # quem tem espelho e não está no Cadastro entra com o nome da aba Bonus (ou do arquivo)
    for r in linhas:
        m = re.match(r"\d+-(\d+)-(.+?) \(", r[0])
        mat = int(m.group(1))
        if mat not in cad:
            cad[mat] = [mat, nomes_bonus.get(mat, m.group(2).replace("-", " ").upper()), "A INFORMAR"]
    return linhas, sorted(cad.values(), key=lambda c: c[1])


def montar(linhas, cadastro, saida):
    wb = openpyxl.Workbook()
    leia = wb.active
    leia.title = "Leia-me"
    painel = wb.create_sheet("Painel")
    apu = wb.create_sheet("Apuração")
    par = wb.create_sheet("Parâmetros")
    cad = wb.create_sheet("Cadastro")
    med = wb.create_sheet("Medidas")
    base = wb.create_sheet("Base")
    calc = wb.create_sheet("Cálculo")

    # ---------------- Parâmetros ----------------
    header(par, 1, ["Parâmetro", "Valor", "Observação"], widths=[46, 14, 70])
    params = [
        ("Tolerância de atraso/saída (minutos)", 10, "Igual ao sistema de ponto (limite diário da CLT, art. 58 §1º). Acima disso conta."),
        ("Limite: faltas (com ou sem justificativa)", 0, "Critério 01 do cartaz. Atestado conta como falta."),
        ("Limite: medidas disciplinares", 0, "Critério 02. Lançar na aba Medidas."),
        ("Limite: atrasos sem justificativa", 1, "Critério 03."),
        ("Limite: saídas antecipadas sem justificativa", 1, "Critério 04."),
        ("Limite: atrasos com justificativa", 2, "Critério 05."),
        ("Limite: saídas antecipadas com justificativa", 2, "Critério 06."),
        ("Limite: dias com ajuste manual (A)", 3, "Critério 07. Ajustes coletivos não contam."),
        ("Valor do bônus (R$)", 150, "Informado no cartaz (alimentação)."),
        ("Ajuste coletivo: % mínimo de quem bateu ponto no dia", 0.5, "Ex.: falha de relógio que exigiu ajuste geral."),
        ("Ajuste coletivo: nº mínimo de pessoas ajustadas no dia", 3, "Evita tratar como coletivo um dia com 1 ou 2 pessoas."),
    ]
    for i, (a, b, c) in enumerate(params, 2):
        par.cell(i, 1, a).font = f_txt
        v = par.cell(i, 2, b)
        v.font, v.fill, v.border = f_input, fill_input, box
        v.number_format = "0%" if isinstance(b, float) else ("#,##0.00" if b == 150 else "0")
        par.cell(i, 3, c).font = Font(name=FONT, size=9, color=TXT2)
    P = {k: f"'Parâmetros'!$B${i}" for k, i in zip(
        ["tol", "l_falta", "l_med", "l_atr_s", "l_sai_s", "l_atr_c", "l_sai_c", "l_aj", "valor",
         "col_pct", "col_min"], range(2, 13))}

    listas = [
        ("E", "Situação no espelho que CONTA COMO FALTA", ["FALTA", "ATESTADO"]),
        ("F", "Situação que EXCLUI o dia (não é dia útil)", ["ABONO", "FÉRIAS", "LICENÇA", "FERIADO", "FOLGA"]),
        ("G", "Justificativas aceitas (coluna Justificativa)", ["ABONO", "DECLARAÇÃO", "COMPENSAÇÃO", "ATESTADO", "JUSTIFICADO"]),
        ("H", "Competências (1º dia do mês de fechamento)", None),
    ]
    for col, tit, vals in listas:
        c = par[f"{col}1"]
        c.value, c.font, c.fill, c.alignment, c.border = tit, f_head, fill_head, center, box
        par.column_dimensions[col].width = 24
        for i in range(15):
            cell = par[f"{col}{i + 2}"]
            cell.font, cell.fill, cell.border = f_input, fill_input, box
            if vals and i < len(vals):
                cell.value = vals[i]
    for i in range(NCOMP):
        y, m = divmod(10 - 1 + i, 12)
        c = par[f"H{i + 2}"]
        c.value, c.number_format = date(2026 + y, m + 1, 1), "mm/yyyy"
    par.row_dimensions[1].height = 42
    LF, LX, LJ = "'Parâmetros'!$E$2:$E$16", "'Parâmetros'!$F$2:$F$16", "'Parâmetros'!$G$2:$G$16"
    COMP = "'Parâmetros'!$H$2:$H$13"
    par.freeze_panes = "A2"

    # ---------------- Cadastro ----------------
    header(cad, 1, ["Matrícula", "Nome", "Função"], widths=[12, 40, 30])
    for i in range(NCAD):
        for j in range(3):
            c = cad.cell(i + 2, j + 1, cadastro[i][j] if i < len(cadastro) else None)
            c.font, c.fill, c.border = f_input, fill_input, box
    cad.freeze_panes = "A2"

    # ---------------- Medidas ----------------
    header(med, 1, ["Competência (dd/mm/aaaa = 1º dia)", "Matrícula", "Nome (automático)", "Quantidade", "Descrição"],
           widths=[22, 12, 40, 12, 50])
    for r in range(2, NMED + 2):
        for col in "ABDE":
            c = med[f"{col}{r}"]
            c.font, c.fill, c.border = f_input, fill_input, box
        med[f"A{r}"].number_format = "mm/yyyy"
        med[f"C{r}"] = f'=IF(B{r}="","",IFERROR(INDEX(Cadastro!$B$2:$B${NCAD + 1},MATCH(B{r},Cadastro!$A$2:$A${NCAD + 1},0)),"NÃO CADASTRADO"))'
        med[f"C{r}"].font, med[f"C{r}"].border = f_txt, box
    med.freeze_panes = "A2"

    # ---------------- Base ----------------
    calc_cols = [
        ("Válida", "=IF(ISNUMBER(-LEFT(B{r},2)),1,0)", "0"),
        ("Matrícula", '=IF(K{r}=1,--MID(A{r},FIND("-",A{r})+1,FIND("-",A{r},FIND("-",A{r})+1)-FIND("-",A{r})-1),"")', "0"),
        ("Nome", f'=IF(K{{r}}=1,IFERROR(INDEX(Cadastro!$B$2:$B${NCAD + 1},MATCH(L{{r}},Cadastro!$A$2:$A${NCAD + 1},0)),"NÃO CADASTRADO"),"")', "@"),
        ("Data", '=IF(K{r}=1,IF(ISNUMBER(B{r}),B{r},DATE(2000+MID(B{r},7,2),MID(B{r},4,2),LEFT(B{r},2))),"")', "dd/mm/yyyy"),
        ("Competência", '=IF(K{r}=1,DATE(YEAR(N{r}-15),MONTH(N{r}-15)+1,1),"")', "mm/yyyy"),
        ("Dia previsto", "=IF(AND(K{r}=1,LEN(D{r})>=11),1,0)", "0"),
        ("Jornada prevista", f"=IF(P{{r}}=1,{t('D{r}', 7)}-{t('D{r}', 1)}+IF(LEN(E{{r}})>=11,{t('E{r}', 7)}-{t('E{r}', 1)},0),0)", HM),
        ("Entrada prevista", f'=IF(P{{r}}=1,{t("D{r}", 1)},"")', "hh:mm"),
        ("Saída prevista", f'=IF(P{{r}}=1,IF(LEN(E{{r}})>=11,{t("E{r}", 7)},{t("D{r}", 7)}),"")', "hh:mm"),
        ("Horas trabalhadas", f"=IF(K{{r}}=1,IF(ISNUMBER(C{{r}}),C{{r}},{t('C{r}', 1)}),0)", HM),
        ("Situação", '=IF(K{r}<>1,"",IF(ISNUMBER(-LEFT(F{r},2)),"MARCAÇÃO",UPPER(TRIM(F{r}&""))))', "@"),
        ("Falta", f'=IF(AND(P{{r}}=1,U{{r}}<>"",COUNTIF({LF},U{{r}})>0),1,0)', "0"),
        ("Dia excluído", f'=IF(AND(P{{r}}=1,U{{r}}<>"",COUNTIF({LX},U{{r}})>0),1,0)', "0"),
        ("Dia considerado", "=P{r}*(1-W{r})", "0"),
        ("Entrada real", f'=IF(AND(X{{r}}=1,U{{r}}="MARCAÇÃO"),{t("F{r}", 1)},"")', "hh:mm"),
        ("Texto última batida", '=IF(AND(X{r}=1,U{r}="MARCAÇÃO"),RIGHT(TRIM(LEFT(IF(LEN(G{r})>=5,G{r},F{r}),FIND("(",IF(LEN(G{r})>=5,G{r},F{r})&"(")-1)),5),"")', "@"),
        ("Saída real", f'=IF(Z{{r}}="","",{t("Z{r}", 1)})', "hh:mm"),
        ("Saldo do dia (min)", "=IF(X{r}=1,ROUND((T{r}-Q{r})*1440,0),0)", "0"),
        ("Justificado", f'=IF(K{{r}}<>1,0,IF(OR(AND(TRIM(H{{r}}&"")<>"",COUNTIF({LJ},UPPER(TRIM(H{{r}}&"")))>0),ISNUMBER(SEARCH("(AB)",F{{r}}&G{{r}})),ISNUMBER(SEARCH("(AT)",F{{r}}&G{{r}}))),1,0))', "0"),
        ("Atraso (min)", '=IF(Y{r}="",0,ROUND((Y{r}-R{r})*1440,0))', "0"),
        ("Atraso", f"=IF(AD{{r}}>{P['tol']},1,0)", "0"),
        ("Saída antecipada (min)", '=IF(AA{r}="",0,ROUND((S{r}-AA{r})*1440,0))', "0"),
        ("Saída antecipada", f"=IF(AND(AF{{r}}>{P['tol']},AB{{r}}<0),1,0)", "0"),
        ("Atraso s/ just.", "=AE{r}*(1-AC{r})", "0"),
        ("Atraso c/ just.", "=AE{r}*AC{r}", "0"),
        ("Saída s/ just.", "=AG{r}*(1-AC{r})", "0"),
        ("Saída c/ just.", "=AG{r}*AC{r}", "0"),
        ("Ajuste (A)", '=IF(AND(K{r}=1,ISNUMBER(SEARCH("(A)",F{r}&G{r}))),1,0)', "0"),
        ("Ajuste coletivo",
         f'=IF(AL{{r}}=1,IF(AND(COUNTIFS($N$2:$N${BASE_ROWS + 1},N{{r}},$AL$2:$AL${BASE_ROWS + 1},1)>={P["col_min"]},'
         f'COUNTIFS($N$2:$N${BASE_ROWS + 1},N{{r}},$AL$2:$AL${BASE_ROWS + 1},1)/COUNTIFS($N$2:$N${BASE_ROWS + 1},N{{r}},$U$2:$U${BASE_ROWS + 1},"MARCAÇÃO")>={P["col_pct"]}),1,0),0)', "0"),
        ("Ajuste válido", "=AL{r}*(1-AM{r})", "0"),
        ("Retorno intervalo atrasado",
         f'=IF(AND(X{{r}}=1,U{{r}}="MARCAÇÃO",LEN(E{{r}})>=11,LEN(F{{r}})>=11,LEN(G{{r}})>=5),'
         f'IF(ROUND(({t("G{r}", 1)}-{t("F{r}", 7)}-({t("E{r}", 1)}-{t("D{r}", 7)}))*1440,0)>{P["tol"]},1,0),0)', "0"),
        ("Horas perdidas", "=IF(X{r}=1,MAX(0,Q{r}-T{r}),0)", HM),
        ("Horas previstas", "=X{r}*Q{r}", HM),
        ("Dia sem ocorrência", "=IF(AND(X{r}=1,V{r}=0,AE{r}=0,AG{r}=0),1,0)", "0"),
    ]
    first_calc = 11  # coluna K
    titles = LAYOUT + [c[0] for c in calc_cols]
    header(base, 1, titles)
    for i in range(first_calc, len(titles) + 1):
        base.cell(1, i).fill = fill_calc_head
    for i in range(1, len(titles) + 1):
        base.column_dimensions[L(i)].width = 14
    base.column_dimensions["A"].width = 48
    base.row_dimensions[1].height = 42
    # sanidade: as letras usadas nas fórmulas batem com a posição de cada coluna
    expected = {"K": "Válida", "L": "Matrícula", "N": "Data", "U": "Situação", "Z": "Texto última batida",
                "AC": "Justificado", "AL": "Ajuste (A)", "AR": "Dia sem ocorrência"}
    for col, name in expected.items():
        assert titles[openpyxl.utils.column_index_from_string(col) - 1] == name, (col, name)

    for r in range(2, BASE_ROWS + 2):
        src = linhas[r - 2] if r - 2 < len(linhas) else None
        for j in range(10):
            if src is not None and src[j] is not None:
                base.cell(r, j + 1, src[j])
        for k, (_, f, fmt) in enumerate(calc_cols):
            c = base.cell(r, first_calc + k, f.format(r=r))
            c.number_format = fmt
    base.freeze_panes = "B2"
    base.auto_filter.ref = f"A1:{L(len(titles))}{BASE_ROWS + 1}"

    # ---------------- Cálculo (competência x colaborador) ----------------
    ccols = ["Competência", "Matrícula", "Nome", "Função", "Dias úteis considerados", "Dias sem ocorrência",
             "Faltas", "Medidas disciplinares", "Atrasos s/ just.", "Atrasos c/ just.", "Saídas s/ just.",
             "Saídas c/ just.", "Dias com ajuste (A)", "Retornos de intervalo atrasados", "Horas previstas",
             "Horas perdidas", "Status", "Motivo", "Bônus (R$)", "Absenteísmo %", "Assiduidade %"]
    header(calc, 1, ccols, widths=[12, 10, 36, 26] + [12] * 12 + [12, 48, 12, 12, 12])
    rng = lambda col: f"Base!${col}$2:${col}${BASE_ROWS + 1}"
    crit = f"{rng('O')},$A{{r}},{rng('L')},$B{{r}}"
    for i in range(NCOMP):
        for j in range(NCAD):
            r = 2 + i * NCAD + j
            calc[f"A{r}"] = f"=IF('Parâmetros'!$H${i + 2}=\"\",\"\",'Parâmetros'!$H${i + 2})"
            calc[f"B{r}"] = f'=IF(OR(A{r}="",Cadastro!$A${j + 2}=""),"",Cadastro!$A${j + 2})'
            calc[f"C{r}"] = f'=IF(B{r}="","",Cadastro!$B${j + 2})'
            calc[f"D{r}"] = f'=IF(B{r}="","",Cadastro!$C${j + 2}&"")'
            c = crit.format(r=r)
            for col, src in zip("EFGIJKLMNOP", ["X", "AR", "V", "AH", "AI", "AJ", "AK", "AN", "AO", "AQ", "AP"]):
                calc[f"{col}{r}"] = f'=IF(B{r}="","",SUMIFS({rng(src)},{c}))'
            calc[f"H{r}"] = f'=IF(B{r}="","",SUMIFS(Medidas!$D$2:$D${NMED + 1},Medidas!$A$2:$A${NMED + 1},A{r},Medidas!$B$2:$B${NMED + 1},B{r}))'
            calc[f"Q{r}"] = (f'=IF(B{r}="","",IF(SUMIFS({rng("K")},{c})=0,"SEM ESPELHO",IF(E{r}=0,"SEM DIAS ÚTEIS",'
                             f'IF(OR(G{r}>{P["l_falta"]},H{r}>{P["l_med"]},I{r}>{P["l_atr_s"]},K{r}>{P["l_sai_s"]},'
                             f'J{r}>{P["l_atr_c"]},L{r}>{P["l_sai_c"]},M{r}>{P["l_aj"]}),"NÃO APTO","APTO"))))')
            calc[f"R{r}"] = (f'=IF(Q{r}<>"NÃO APTO","",'
                             f'IF(G{r}>{P["l_falta"]},G{r}&" falta(s); ","")&IF(H{r}>{P["l_med"]},H{r}&" medida(s); ","")'
                             f'&IF(I{r}>{P["l_atr_s"]},I{r}&" atraso(s) s/ just.; ","")&IF(K{r}>{P["l_sai_s"]},K{r}&" saída(s) s/ just.; ","")'
                             f'&IF(J{r}>{P["l_atr_c"]},J{r}&" atraso(s) c/ just.; ","")&IF(L{r}>{P["l_sai_c"]},L{r}&" saída(s) c/ just.; ","")'
                             f'&IF(M{r}>{P["l_aj"]},M{r}&" dia(s) com ajuste; ",""))')
            calc[f"S{r}"] = f'=IF(B{r}="","",IF(Q{r}="APTO",{P["valor"]},0))'
            calc[f"T{r}"] = f'=IF(B{r}="","",IF(O{r}=0,0,P{r}/O{r}))'
            calc[f"U{r}"] = f'=IF(B{r}="","",IF(E{r}=0,0,F{r}/E{r}))'
            calc[f"A{r}"].number_format = "mm/yyyy"
            for col in "OP":
                calc[f"{col}{r}"].number_format = HM
            calc[f"S{r}"].number_format = "#,##0.00"
            calc[f"T{r}"].number_format = calc[f"U{r}"].number_format = "0.0%"
    calc.freeze_panes = "E2"

    # ---------------- Painel: seletor ----------------
    SEL = "Painel!$C$4"
    ISEL = f"MATCH({SEL},{COMP},0)"

    # ---------------- Apuração (competência selecionada) ----------------
    apu["A1"] = "APURAÇÃO DO BÔNUS ASSIDUIDADE"
    apu["A1"].font = Font(name=FONT, size=14, bold=True, color=AZUL_ESC)
    apu["A2"] = f'="Competência: "&TEXT(MONTH({SEL}),"00")&"/"&YEAR({SEL})&"  ·  altere no Painel (célula C4)"'
    apu["A2"].font = Font(name=FONT, size=10, color=TXT2)
    acols = ccols[1:] + ["Ocorrências (total)", "Chave ranking"]
    header(apu, 4, acols, widths=[10, 36, 26] + [11] * 12 + [12, 46, 11, 11, 11, 11, 9])
    apu.row_dimensions[4].height = 54
    for j in range(NCAD):
        r = 5 + j
        idx = f"({ISEL}-1)*{NCAD}+{j + 1}"
        for k in range(len(ccols) - 1):
            src = L(k + 2)
            c = apu.cell(r, k + 1, f'=IFERROR(INDEX(\'Cálculo\'!${src}$2:${src}${NCOMP * NCAD + 1},{idx}),"")')
            c.font, c.border = f_txt, box
            c.number_format = calc[f"{src}2"].number_format
        apu[f"U{r}"] = f'=IF(A{r}="","",F{r}+G{r}+H{r}+I{r}+J{r}+K{r})'
        apu[f"V{r}"] = f'=IF(OR(A{r}="",P{r}="SEM ESPELHO"),-1,U{r}+(100-ROW())/1000)'
        for col in "UV":
            apu[f"{col}{r}"].font, apu[f"{col}{r}"].border = f_txt, box
    last = 4 + NCAD
    tr = last + 1
    apu[f"B{tr}"] = "TOTAL EQUIPE"
    for col in "DEFGHIJKLMNO":
        apu[f"{col}{tr}"] = f"=SUM({col}5:{col}{last})"
        apu[f"{col}{tr}"].number_format = HM if col in "NO" else "0"
    apu[f"R{tr}"] = f"=SUM(R5:R{last})"
    apu[f"R{tr}"].number_format = "#,##0.00"
    apu[f"S{tr}"] = f"=IF(N{tr}=0,0,O{tr}/N{tr})"
    apu[f"T{tr}"] = f"=IF(D{tr}=0,0,E{tr}/D{tr})"
    apu[f"S{tr}"].number_format = apu[f"T{tr}"].number_format = "0.0%"
    for col in range(1, 21):
        c = apu.cell(tr, col)
        c.font, c.fill, c.border = f_bold, fill_gelo, box
    apu.column_dimensions["V"].hidden = True
    apu.freeze_panes = "C5"
    rng_p = f"P5:P{last}"
    apu.conditional_formatting.add(rng_p, FormulaRule(formula=['$P5="APTO"'], fill=PatternFill("solid", fgColor=OK_F), font=Font(name=FONT, bold=True, color=OK)))
    apu.conditional_formatting.add(rng_p, FormulaRule(formula=['$P5="NÃO APTO"'], fill=PatternFill("solid", fgColor=CRIT_F), font=Font(name=FONT, bold=True, color=CRIT)))
    # destaca o critério que estourou
    for col, lim in zip("FGHIJKL", ["l_falta", "l_med", "l_atr_s", "l_atr_c", "l_sai_s", "l_sai_c", "l_aj"]):
        apu.conditional_formatting.add(f"{col}5:{col}{last}", FormulaRule(
            formula=[f'AND(ISNUMBER({col}5),{col}5>{P[lim]})'], font=Font(name=FONT, bold=True, color=CRIT)))

    # ---------------- Painel ----------------
    for col, w in zip("ABCDEFGHIJKLMNOPQ", [2, 16, 20] + [14] * 14):
        painel.column_dimensions[col].width = w
    painel.sheet_view.showGridLines = False
    for r in range(1, 3):
        for c in range(1, 18):
            painel.cell(r, c).fill = fill_head
    painel["B1"] = "SECLIEN · PAINEL DE ASSIDUIDADE E ABSENTEÍSMO"
    painel["B1"].font = Font(name=FONT, size=16, bold=True, color="FFFFFF")
    painel["B2"] = "Bônus Assiduidade R$ 150 · base: espelhos de ponto (Base) · regras na aba Parâmetros"
    painel["B2"].font = Font(name=FONT, size=10, color="FFFFFF")
    painel.row_dimensions[1].height = 30
    painel["B4"] = "Competência:"
    painel["B4"].font = f_bold
    painel["C4"] = date(2026, 12, 1)
    painel["C4"].number_format = "mm/yyyy"
    painel["C4"].font, painel["C4"].fill, painel["C4"].border = Font(name=FONT, size=12, bold=True, color="0000FF"), fill_input, box
    dv = DataValidation(type="list", formula1=f"={COMP}", allow_blank=False)
    painel.add_data_validation(dv)
    dv.add("C4")
    painel["E4"] = f'="Período: 16/"&TEXT(MONTH(EDATE({SEL},-1)),"00")&"/"&YEAR(EDATE({SEL},-1))&" a 15/"&TEXT(MONTH({SEL}),"00")&"/"&YEAR({SEL})'
    painel["E4"].font = Font(name=FONT, size=10, color=TXT2)

    T = f"Apuração!$%s${tr}"
    EV0 = 34  # primeira linha da tabela de evolução
    prev = f"IFERROR(INDEX($%s${EV0}:$%s${EV0 + NCOMP - 1},MATCH(EDATE({SEL},-1),$B${EV0}:$B${EV0 + NCOMP - 1},0)),\"\")"
    kpis = [
        ("ABSENTEÍSMO", f"={T % 'S'}", "0.0%", "Horas perdidas ÷ horas previstas", "E"),
        ("ASSIDUIDADE", f"={T % 'T'}", "0.0%", "Dias sem ocorrência ÷ dias úteis", "H"),
        ("EQUIPE APTA", f'=COUNTIF(Apuração!$P$5:$P${last},"APTO")&" de "&(COUNTIF(Apuração!$P$5:$P${last},"APTO")+COUNTIF(Apuração!$P$5:$P${last},"NÃO APTO"))',
         "@", "Colaboradores aptos ao bônus", None),
        ("% APTA", f'=IFERROR(COUNTIF(Apuração!$P$5:$P${last},"APTO")/(COUNTIF(Apuração!$P$5:$P${last},"APTO")+COUNTIF(Apuração!$P$5:$P${last},"NÃO APTO")),0)',
         "0%", "Aptos ÷ elegíveis com espelho", "K"),
        ("CUSTO DO BÔNUS", f"={T % 'R'}", '"R$ "#,##0.00', "Aptos × valor do bônus", None),
        ("FALTAS", f"={T % 'F'}", "0", "Dias (atestado incluso)", None),
        ("ATRASOS", f"={T % 'H'}+{T % 'I'}", "0", "Com e sem justificativa", None),
        ("SAÍDAS ANTECIP.", f"={T % 'J'}+{T % 'K'}", "0", "Com e sem justificativa", None),
    ]
    for k, (lab, f, fmt, sub, evcol) in enumerate(kpis):
        col = 2 + (k % 4) * 2 if k < 4 else 2 + (k % 4) * 2
        row = 6 if k < 4 else 11
        cl, cr = L(col), L(col + 1)
        for rr in range(row, row + 4):
            for cc in (col, col + 1):
                painel.cell(rr, cc).fill = fill_gelo
        painel.merge_cells(f"{cl}{row}:{cr}{row}")
        painel.merge_cells(f"{cl}{row + 1}:{cr}{row + 1}")
        painel.merge_cells(f"{cl}{row + 2}:{cr}{row + 2}")
        painel.merge_cells(f"{cl}{row + 3}:{cr}{row + 3}")
        painel[f"{cl}{row}"] = lab
        painel[f"{cl}{row}"].font = Font(name=FONT, size=9, bold=True, color=TXT2)
        painel[f"{cl}{row + 1}"] = f
        painel[f"{cl}{row + 1}"].number_format = fmt
        painel[f"{cl}{row + 1}"].font = Font(name=FONT, size=22, bold=True, color=AZUL_ESC)
        painel[f"{cl}{row + 2}"] = sub
        painel[f"{cl}{row + 2}"].font = Font(name=FONT, size=8, color=TXT2)
        if evcol:
            p = prev % (evcol, evcol)
            painel[f"{cl}{row + 3}"] = (f'=IF({p}="","sem mês anterior","vs. mês anterior: "&IF({cl}{row + 1}-{p}>=0,"+","")'
                                         f'&ROUND(({cl}{row + 1}-{p})*100,1)&" p.p.")')
            painel[f"{cl}{row + 3}"].font = Font(name=FONT, size=8, italic=True, color=TXT2)
        for rr in range(row, row + 4):
            painel[f"{cl}{rr}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        painel.row_dimensions[row + 1].height = 34

    # Evolução mensal
    painel[f"B{EV0 - 2}"] = "EVOLUÇÃO MENSAL"
    painel[f"B{EV0 - 2}"].font = Font(name=FONT, size=12, bold=True, color=AZUL_ESC)
    ev_cols = ["Competência", "Horas previstas", "Horas perdidas", "Absenteísmo %", "Dias úteis", "Dias sem ocorrência",
               "Assiduidade %", "Elegíveis", "Aptos", "% equipe apta", "Custo bônus (R$)", "Faltas", "Atrasos",
               "Saídas antecip.", "Ajustes válidos"]
    for k, h in enumerate(ev_cols):
        c = painel.cell(EV0 - 1, 2 + k, h)
        c.font, c.fill, c.alignment, c.border = f_head, fill_head, center, box
    painel.row_dimensions[EV0 - 1].height = 32
    CR = lambda col: f"'Cálculo'!${col}$2:${col}${NCOMP * NCAD + 1}"
    for i in range(NCOMP):
        r = EV0 + i
        s = lambda col: f"SUMIFS({CR(col)},{CR('A')},$B{r})"
        painel[f"B{r}"] = f"='Parâmetros'!$H${i + 2}"
        painel[f"C{r}"] = f"={s('O')}"
        painel[f"D{r}"] = f"={s('P')}"
        painel[f"E{r}"] = f"=IF(C{r}=0,0,D{r}/C{r})"
        painel[f"F{r}"] = f"={s('E')}"
        painel[f"G{r}"] = f"={s('F')}"
        painel[f"H{r}"] = f"=IF(F{r}=0,0,G{r}/F{r})"
        painel[f"I{r}"] = f"=COUNTIFS({CR('A')},$B{r},{CR('Q')},\"APTO\")+COUNTIFS({CR('A')},$B{r},{CR('Q')},\"NÃO APTO\")"
        painel[f"J{r}"] = f"=COUNTIFS({CR('A')},$B{r},{CR('Q')},\"APTO\")"
        painel[f"K{r}"] = f"=IF(I{r}=0,0,J{r}/I{r})"
        painel[f"L{r}"] = f"={s('S')}"
        painel[f"M{r}"] = f"={s('G')}"
        painel[f"N{r}"] = f"={s('I')}+{s('J')}"
        painel[f"O{r}"] = f"={s('K')}+{s('L')}"
        painel[f"P{r}"] = f"={s('M')}"
        fmts = ["mm/yy", HM, HM, "0.0%", "0;-0;", "0", "0.0%", "0", "0", "0%", "#,##0.00", "0", "0", "0", "0"]
        for col in "CDEFGHIJKLMNOP":  # mês sem dias úteis fica em branco
            f = painel[f"{col}{r}"].value[1:]
            painel[f"{col}{r}"] = f'=IF({s("E")}=0,"",{f})' if col != "F" else f"={f}"
        for k, fmt in enumerate(fmts):
            c = painel.cell(r, 2 + k)
            c.number_format, c.font, c.border = fmt, f_txt, box
            c.alignment = Alignment(horizontal="center")
    painel.conditional_formatting.add(f"B{EV0}:P{EV0 + NCOMP - 1}", FormulaRule(
        formula=[f"$B{EV0}={SEL}"], fill=PatternFill("solid", fgColor="FFF2CC"), font=Font(name=FONT, bold=True)))

    # Ranking de ocorrências (competência selecionada)
    RK0 = EV0 + NCOMP + 3
    painel[f"B{RK0 - 2}"] = "RANKING DE OCORRÊNCIAS NA COMPETÊNCIA (TOP 10)"
    painel[f"B{RK0 - 2}"].font = Font(name=FONT, size=12, bold=True, color=AZUL_ESC)
    rk_cols = ["Pos.", "Colaborador", "Faltas", "Atrasos", "Saídas antecip.", "Total", "Status", "Bônus (R$)"]
    for k, h in enumerate(rk_cols):
        c = painel.cell(RK0 - 1, 2 + k, h)
        c.font, c.fill, c.alignment, c.border = f_head, fill_head, center, box
    AP = lambda col: f"Apuração!${col}$5:${col}${last}"
    for k in range(10):
        r = RK0 + k
        m = f"MATCH(LARGE({AP('V')},{k + 1}),{AP('V')},0)"
        ok = f"LARGE({AP('V')},{k + 1})>=0"
        painel[f"B{r}"] = k + 1
        nm = f"INDEX({AP('B')},{m})"
        painel[f"C{r}"] = f'=IF({ok},LEFT({nm},FIND(" ",{nm}&" ")-1)&" "&TRIM(RIGHT(SUBSTITUTE({nm}," ",REPT(" ",60)),60)),"")'
        painel[f"D{r}"] = f'=IF({ok},INDEX({AP("F")},{m}),"")'
        painel[f"E{r}"] = f'=IF({ok},INDEX({AP("H")},{m})+INDEX({AP("I")},{m}),"")'
        painel[f"F{r}"] = f'=IF({ok},INDEX({AP("J")},{m})+INDEX({AP("K")},{m}),"")'
        painel[f"G{r}"] = f'=IF({ok},INDEX({AP("U")},{m}),"")'
        painel[f"H{r}"] = f'=IF({ok},INDEX({AP("P")},{m}),"")'
        painel[f"I{r}"] = f'=IF({ok},INDEX({AP("R")},{m}),"")'
        for col in "BCDEFGHI":
            c = painel[f"{col}{r}"]
            c.font, c.border = f_txt, box
            c.alignment = Alignment(horizontal="left" if col == "C" else "center")
        painel[f"I{r}"].number_format = "#,##0.00"
    painel.conditional_formatting.add(f"H{RK0}:H{RK0 + 9}", FormulaRule(formula=[f'$H{RK0}="APTO"'], fill=PatternFill("solid", fgColor=OK_F), font=Font(name=FONT, bold=True, color=OK)))
    painel.conditional_formatting.add(f"H{RK0}:H{RK0 + 9}", FormulaRule(formula=[f'$H{RK0}="NÃO APTO"'], fill=PatternFill("solid", fgColor=CRIT_F), font=Font(name=FONT, bold=True, color=CRIT)))

    # Gráficos
    def base_chart(title, ytitle, fmt):
        ch = BarChart()
        ch.title, ch.style, ch.height, ch.width = title, 10, 7.5, 15.5
        ch.y_axis.title = ytitle
        ch.y_axis.numFmt = fmt
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.roundedCorners = False
        ch.gapWidth = 60
        return ch

    cats = Reference(painel, min_col=2, min_row=EV0, max_row=EV0 + NCOMP - 1)
    for col, title, anchor, color in [(5, "Absenteísmo % por competência", "B16", AZUL),
                                      (11, "% da equipe apta ao bônus", "H16", SERIES[2])]:
        ch = base_chart(title, None, "0%")
        ch.add_data(Reference(painel, min_col=col, min_row=EV0, max_row=EV0 + NCOMP - 1), titles_from_data=False)
        ch.set_categories(cats)
        ch.legend = None
        s = ch.series[0]
        s.graphicalProperties.solidFill = color
        s.graphicalProperties.line.solidFill = color
        painel.add_chart(ch, anchor)

    ch = base_chart("Ocorrências por colaborador", None, "0")
    ch.type, ch.grouping, ch.overlap = "bar", "stacked", 100
    ch.add_data(Reference(painel, min_col=4, max_col=6, min_row=RK0 - 1, max_row=RK0 + 9), titles_from_data=True)
    ch.set_categories(Reference(painel, min_col=3, min_row=RK0, max_row=RK0 + 9))
    ch.x_axis.scaling.orientation = "maxMin"
    ch.height, ch.width = 9, 17
    ch.legend.position = "b"
    ch.legend.overlay = False
    for s, color in zip(ch.series, SERIES):
        s.graphicalProperties.solidFill = color
        s.graphicalProperties.line.solidFill = "FFFFFF"
    painel.add_chart(ch, f"K{RK0 - 2}")

    # ---------------- Leia-me ----------------
    leia.column_dimensions["A"].width = 3
    leia.column_dimensions["B"].width = 120
    leia.sheet_view.showGridLines = False
    texto = [
        ("h", "PAINEL DE ASSIDUIDADE E ABSENTEÍSMO · SECLIEN"),
        ("", "Todo o cálculo é feito por fórmulas. Você só mexe nas células de fundo amarelo e texto azul."),
        ("s", "ROTINA MENSAL (após o fechamento do ponto, dia 16)"),
        ("", "1. Aba Base: cole as linhas da importação do mês (10 colunas: Nome da Origem … HE totais) logo abaixo da última linha preenchida, sem o cabeçalho."),
        ("", "   Linhas de total (sem data) são ignoradas automaticamente. Capacidade: 4.000 linhas (~12 meses para 11 pessoas)."),
        ("", "2. Coluna Justificativa (H) da Base: registre ABONO, DECLARAÇÃO, COMPENSAÇÃO ou ATESTADO quando houver documento. Sem isso, a ocorrência conta como SEM justificativa."),
        ("", "3. Aba Medidas: lance advertências do mês (competência, matrícula, quantidade)."),
        ("", "4. Aba Cadastro: inclua colaboradores novos (matrícula = número entre o CPF e o nome no arquivo do espelho)."),
        ("", "5. Painel, célula C4: escolha a competência. Apuração e Painel se atualizam."),
        ("s", "CRITÉRIOS DO BÔNUS (limites na aba Parâmetros; estourar qualquer um = NÃO APTO)"),
        ("", "01 Faltas: 0 (com ou sem justificativa; atestado conta) · 02 Medidas disciplinares: 0 · 03 Atrasos sem justificativa: até 1"),
        ("", "04 Saídas antecipadas sem justificativa: até 1 · 05 Atrasos com justificativa: até 2 · 06 Saídas com justificativa: até 2 · 07 Dias com ajuste manual (A): até 3"),
        ("s", "COMO CADA OCORRÊNCIA É IDENTIFICADA"),
        ("", "Dia útil: dia com horário previsto no espelho. Férias, folga, feriado e abono do dia inteiro ficam fora da conta."),
        ("", "Falta: dia útil com situação FALTA ou ATESTADO no espelho."),
        ("", "Atraso: 1ª batida depois da entrada prevista + tolerância (10 min, igual ao sistema de ponto)."),
        ("", "Saída antecipada: última batida antes da saída prevista − tolerância E saldo do dia negativo (quem entrou antes e cumpriu a jornada não é penalizado)."),
        ("", "Justificada: coluna Justificativa com termo aceito (Parâmetros) ou marcação (AB) abono parcial / (AT) atestado parcial no dia."),
        ("", "Ajuste: dia com marcação (A). Ajuste coletivo (≥50% de quem bateu ponto no dia e ≥3 pessoas, ex.: falha do relógio) não conta."),
        ("", "Retorno de intervalo atrasado: informativo, não entra no bônus."),
        ("s", "INDICADORES"),
        ("", "Absenteísmo % = horas perdidas ÷ horas previstas. Horas perdidas = jornada prevista − horas trabalhadas, quando positiva (faltas, atestados, atrasos e saídas)."),
        ("", "   Leitura: quanto menor, melhor. Referência usual de mercado: até 3% saudável; acima de 5% exige ação."),
        ("", "Assiduidade % = dias úteis sem falta, atraso ou saída antecipada ÷ dias úteis. Quanto maior, melhor."),
        ("", "% equipe apta = aptos ÷ colaboradores com espelho e dias úteis na competência. Custo do bônus = aptos × valor do bônus."),
        ("s", "LEGENDA"),
        ("", "Fundo amarelo + texto azul = entrada manual. Cabeçalho azul-escuro = dado colado. Cabeçalho azul = cálculo (não editar)."),
        ("", "Abas Base e Cálculo são o motor. Apuração mostra a competência escolhida no Painel."),
        ("s", "PONTOS DE ATENÇÃO"),
        ("", "Validar com RH/Jurídico o corte do bônus por atestado médico (critério 01)."),
        ("", "Sempre importe a versão mais recente do espelho (ex.: um dia pode mudar de Falta para Abono entre versões)."),
    ]
    for i, (kind, txt) in enumerate(texto, 2):
        c = leia.cell(i, 2, txt)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if kind == "h":
            c.font = Font(name=FONT, size=16, bold=True, color=AZUL_ESC)
        elif kind == "s":
            c.font = Font(name=FONT, size=11, bold=True, color="FFFFFF")
            c.fill = fill_head
        else:
            c.font = f_txt

    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if c.font and c.font.name != FONT:
                    c.font = Font(name=FONT, size=c.font.size, bold=c.font.bold, color=c.font.color)
    wb.active = 1
    wb.calculation.fullCalcOnLoad = True
    wb.save(saida)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    linhas, cadastro = ler_importacao(sys.argv[1])
    montar(linhas, cadastro, sys.argv[2])
    print(f"{len(linhas)} linhas de espelho, {len(cadastro)} colaboradores -> {sys.argv[2]}")
