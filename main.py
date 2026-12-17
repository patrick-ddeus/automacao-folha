import re
import unicodedata
from copy import copy
from pathlib import Path

import openpyxl
import pdfplumber

ENTRADA, SAIDA = Path("entrada"), Path("saida")
SALARIOS = Path(__file__).parent / "salarios.xlsx"  # NOME | SALÁRIO BASE | VALE A PARTIR DE

# coluna do Secullum -> (multiplicador sobre o valor da hora, coluna na aba EXTRAS).
# A empresa paga 80% (não 70%) nas horas que o ponto chama de EX70%.
MULT = {"EX70%": (1.8, "C"), "EX100%": (2.0, "D")}

MESES = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO",
         "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]


def hhmm(s):
    h, m = s.split(":")
    return int(h) + int(m) / 60


def norm(s):
    s = unicodedata.normalize("NFD", str(s)).encode("ascii", "ignore").decode()
    return " ".join(s.upper().split())


def nome_da_linha(linha):
    """Nome do funcionário numa linha do cartão ponto, ou None. O Nº FOLHA é impresso por
    cima de nomes compridos ("SANT4O1S1") e, em alguns modelos, o horário vem na mesma linha."""
    linha = re.split(r"\b(?:SEGUNDA|TERÇA|QUARTA|QUINTA|SEXTA|SÁBADO|DOMINGO)\b", linha)[0]
    nome = " ".join(re.sub(r"\d", "", linha).split())
    return nome if re.search(r"\d", linha) and re.fullmatch(r"[A-ZÀ-Ý]{2}[A-ZÀ-Ý ]+", nome) else None


def paginas_por_funcionario(caminho):
    """[(nº da 1ª página, linhas)] com um item por funcionário: o PDF pode ter um só cartão
    ou vários (cada "NOME:" começa um novo; página sem "NOME:" continua o anterior)."""
    grupos = []
    with pdfplumber.open(caminho) as pdf:
        for n, pg in enumerate(pdf.pages, 1):
            linhas = (pg.extract_text() or "").splitlines()
            if any("NOME:" in l for l in linhas) or not grupos:
                grupos.append((n, []))
            grupos[-1][1].extend(linhas)
    return grupos


def ler_cartao(linhas):
    """(nome, mês, ano, empresa_upsea, {coluna: horas}) de um cartão ponto Secullum."""
    i_nome = next((i for i, l in enumerate(linhas) if "NOME:" in l), None)
    nome = i_nome is not None and next((n for l in linhas[i_nome + 1:] if (n := nome_da_linha(l))), None)
    if not nome:
        raise ValueError("não consegui ler o nome do funcionário")
    num, ano = re.search(r"Período: \d\d/(\d\d)/(\d{4})", "\n".join(linhas)).groups()
    mes, ano = MESES[int(num) - 1], int(ano)
    upsea = any("UP SEA" in l for l in linhas)

    cab = next(l for l in linhas if "NORMAIS" in l and "CARGA" in l).split()
    cab = cab[cab.index("NORMAIS"):]
    tot = next(l for l in linhas if l.startswith("TOTAIS")).split()[1:]
    if len(cab) != len(tot):
        raise ValueError(f"colunas ({cab}) não batem com totais ({tot})")
    return nome, mes, ano, upsea, {c: hhmm(v) for c, v in zip(cab, tot)}


def ler_pdf(caminho):
    """Lista com o cartão de cada funcionário do PDF (ver ler_cartao)."""
    return [ler_cartao(linhas) for _, linhas in paginas_por_funcionario(caminho)]


def mesmo_nome(a, b):
    """Mesma pessoa, ignorando de/da/dos: um é o começo do outro (truncado/abreviado), ou o menor
    (3+ partes) só omite nomes do meio. Não aceita erro de digitação. Recebe nomes normalizados."""
    a, b = ([p for p in n.split() if p not in ("DE", "DA", "DO", "DAS", "DOS", "E")] for n in (a, b))
    curto, longo = sorted((a, b), key=len)
    if " ".join(a).startswith(" ".join(b)) or " ".join(b).startswith(" ".join(a)):
        return True
    resto = iter(longo)
    return (len(curto) >= 3 and (curto[0], curto[-1]) == (longo[0], longo[-1])
            and all(p in resto for p in curto))


def competencia(v):
    """(ano, mês) de uma data do Excel ou de um texto "MM/AAAA"."""
    if hasattr(v, "month"):
        return v.year, v.month
    m, a = str(v).strip().split("/")
    return int(a), int(m)


def valor_hora(nome, ano, mes):
    """(salário / 220, (ano, mês) em que passou a valer), lido de salarios.xlsx.
    Vale a linha mais recente até a competência; None se não houver ou for ambíguo."""
    wb = openpyxl.load_workbook(SALARIOS, data_only=True, read_only=True)
    cheio, linhas = norm(nome), []
    for i, linha in enumerate(wb.worksheets[0].iter_rows(min_row=2, max_col=3, values_only=True), 2):
        quem, sal, desde = (*linha, None, None, None)[:3]
        if not quem or not mesmo_nome(norm(quem), cheio):
            continue
        try:
            desde = competencia(desde)
            assert isinstance(sal, (int, float)) and sal > 0
        except Exception:
            wb.close()
            raise ValueError(f"salarios.xlsx linha {i}: salário ou data inválidos")
        if desde <= (ano, mes):
            linhas.append((norm(quem), desde, sal))
    wb.close()
    if any(q == cheio for q, _, _ in linhas):  # nome exato ganha do abreviado
        linhas = [l for l in linhas if l[0] == cheio]
    if not linhas or len({q for q, _, _ in linhas}) > 1:
        return None
    recente = max(d for _, d, _ in linhas)
    valores = {s for _, d, s in linhas if d == recente}
    return (valores.pop() / 220, recente) if len(valores) == 1 else None


def aba_upsea(wb, mes):
    """Nome da aba UPSEA do mês. Se o nome estiver digitado errado (ex.: "NOVEBRO UPSEA"),
    vale a aba UPSEA que vem logo depois da aba do mês."""
    nome = f"{mes} UPSEA"
    if nome not in wb.sheetnames and mes in wb.sheetnames:
        seguinte = wb.sheetnames[wb.sheetnames.index(mes) + 1:][:1]
        if seguinte and seguinte[0].endswith("UPSEA"):
            return seguinte[0]
    return nome


def modelo_bloco(wb, fora):
    """(aba, linhas [nome, DATA, horas, total]) de um bloco já formatado em outra aba EXTRAS,
    da mais recente para a mais antiga; None se não houver."""
    for ws in reversed(wb.worksheets):
        if not ws.title.endswith("EXTRAS") or ws is fora:
            continue
        for d in range(2, ws.max_row):
            if norm(ws.cell(d, 1).value or "") != "DATA" or not ws.cell(d - 1, 1).fill.fill_type:
                continue
            total = next((r for r in range(d + 2, d + 15)
                          if norm(ws.cell(r, 1).value or "").startswith("VALOR TOTAL")), None)
            if total:
                return ws, [d - 1, d, d + 1, total]
    return None


def aba_extras(wb, mes):
    """Aba '<MÊS> EXTRAS'; cria (logo depois das abas do mês) se não existir."""
    nome = f"{mes} EXTRAS"
    if nome in wb.sheetnames:
        return wb[nome]
    pos = max(wb.sheetnames.index(n) for n in (mes, aba_upsea(wb, mes)) if n in wb.sheetnames) + 1
    ws = wb.create_sheet(nome, pos)
    ws.column_dimensions["A"].width = 60
    modelo = modelo_bloco(wb, ws)
    if modelo:  # mesmas larguras de coluna dos outros meses
        for col, dim in modelo[0].column_dimensions.items():
            if dim.width:
                ws.column_dimensions[col].width = dim.width
    return ws


def processar(wb, cartao):
    nome, mes, ano, upsea, h = cartao
    aba = aba_upsea(wb, mes) if upsea else mes
    if aba not in wb.sheetnames:
        return f"[PULOU] {nome}: a planilha não tem a aba {aba}"
    ws = wb[aba]

    # 1) achar a linha do funcionário e a célula de HORAS EXTRAS (só ela é alterada)
    cabecalho = {norm(c.value): c.column for c in ws[1] if c.value}
    col_nome, col_ex = cabecalho["FUNCIONARIO"], cabecalho["HORAS EXTRAS"]
    cheio = norm(nome)
    linhas = [r for r in range(2, ws.max_row + 1)
              if ws.cell(r, col_nome).value
              and mesmo_nome(norm(ws.cell(r, col_nome).value), cheio)]
    exatas = [r for r in linhas if norm(ws.cell(r, col_nome).value) == cheio]
    if len(exatas) == 1:  # nome completo ganha de uma linha abreviada (ex.: "LUCIANO LECHAR" do bônus)
        linhas = exatas
    if len(linhas) != 1:
        return f"[PULOU] {nome}: {len(linhas)} linhas com esse nome na aba {aba}"
    cel = ws.cell(linhas[0], col_ex)
    na_folha = " ".join(str(ws.cell(linhas[0], col_nome).value).split())
    atual = cel.value
    if not (atual in (None, "") or isinstance(atual, (int, float))
            or (isinstance(atual, str) and atual.startswith("="))):
        return f"[PULOU] {nome}: {cel.coordinate} tem conteúdo que não consigo somar ({atual!r})"

    # 2) valor da hora e horas por percentual
    num = MESES.index(mes) + 1
    if not SALARIOS.exists():
        return f"[ERRO] {nome}: não encontrei o arquivo {SALARIOS.name}"
    achado = valor_hora(nome, ano, num)
    if achado is None:
        return (f"[PULOU] {nome}: sem salário (ou mais de um) em {SALARIOS.name} para "
                f"{num:02d}/{ano}. Confira o nome e a data")
    vh, (a_desde, m_desde) = achado
    desconhecidas = [c for c in h if c.startswith("EX") and c not in MULT]
    if desconhecidas:
        return f"[PULOU] {nome}: coluna sem multiplicador definido: {desconhecidas}"
    partes = [(c, *MULT[c], round(h[c] * 60)) for c in MULT if c in h and round(h[c] * 60)]
    if not partes:
        return f"[OK] {nome}: sem horas extras no ponto, nada a inserir"

    # 3) bloco do funcionário na aba EXTRAS (mesmo formato dos blocos existentes)
    ex = aba_extras(wb, mes)
    if any(norm(ex.cell(r, 1).value or "") == cheio for r in range(1, ex.max_row + 1)):
        return f"[PULOU] {nome}: já existe bloco com o nome completo em '{ex.title}'"
    n = max((c.row for row in ex.iter_rows(max_col=7) for c in row if c.value is not None),
            default=-1) + 2  # aba vazia começa na linha 1; senão pula 1 linha em branco
    ex.cell(n, 1, nome)
    ex.cell(n, 5, vh)
    for col, v in zip("ABCDE", ["DATA", "EMBARCAÇÃO", 0.8, 1, "AD NOT"]):
        ex[f"{col}{n + 1}"] = v
    r = n + 2
    for c, mult, col, mins in partes:
        ex.cell(r, 1, f"{mins // 60:02d}:{mins % 60:02d} a {round((mult - 1) * 100)}% ({c} no ponto)")
        ex[f"{col}{r}"] = f"=({mins}/60)*{mult}*E{n}"
        r += 1
    ex.cell(r, 1, "VALOR TOTAL =>")
    ex[f"E{r}"] = f"=SUM(C{n + 2}:D{r - 1})"
    ex[f"G{r}"] = f"=E{r}"  # a aba soma a coluna G em "PRÉVIA HORA EXTRAS"
    for x in range(n + 2, r + 1):
        for col in "CDEG":
            ex[f"{col}{x}"].number_format = "#,##0.00"
    ex[f"E{n}"].number_format = "#,##0.00"
    modelo = modelo_bloco(wb, ex)
    if modelo:  # mesma aparência dos blocos dos outros meses
        origem, (m_nome, m_data, m_horas, m_total) = modelo
        ex.merge_cells(f"A{n}:D{n}")
        ex.merge_cells(f"A{r}:C{r}")
        for destino, fonte in [(n, m_nome), (n + 1, m_data), (r, m_total),
                               *((x, m_horas) for x in range(n + 2, r))]:
            for col in range(1, 8):
                ex.cell(destino, col)._style = copy(origem.cell(fonte, col)._style)

    # 4) HORAS EXTRAS passa a apontar para o total do bloco, mantendo o que já tinha
    ref = f"'{ex.title}'!E{r}"
    cel.value = f"={ref}" if atual in (None, "") else (
        f"={atual}+{ref}" if isinstance(atual, (int, float)) else f"{atual}+{ref}")
    total = round(sum(mins / 60 * mult * vh for _, mult, _, mins in partes), 2)
    br = lambda v: f"{v:.2f}".replace(".", ",")
    return (f"[OK] {nome}: R$ {br(total)} em horas extras inseridos na aba {ex.title} "
            f"(valor da hora R$ {br(vh)}, salário vigente desde {m_desde:02d}/{a_desde})"
            + (f" - na folha: {na_folha}" if norm(na_folha) != cheio else ""))


def processar_lote(pdfs, planilha, saida=SAIDA, log=print):
    """Processa todos os PDFs na mesma planilha e salva a cópia em `saida`.
    A planilha original nunca é alterada. Retorna o caminho do arquivo salvo."""
    saida = Path(saida)
    saida.mkdir(exist_ok=True)
    wb = openpyxl.load_workbook(planilha)
    for pdf in pdfs:
        onde = Path(pdf).name
        try:
            grupos = paginas_por_funcionario(pdf)
        except Exception as e:
            log(f"[ERRO] {onde}: {e}")
            continue
        for pagina, linhas in grupos:  # um erro num funcionário não derruba os outros
            try:
                log(processar(wb, ler_cartao(linhas)))
            except Exception as e:
                log(f"[ERRO] {onde}, página {pagina}: {e or type(e).__name__}")
    destino = saida / Path(planilha).name
    # openpyxl guarda o caminho do vínculo externo com outro Id (rId2) e o arquivo sai
    # quebrado: o Excel só abre "recuperando". O Id tem que ser o que o vínculo referencia.
    for link in wb._external_links:
        link.file_link.Id = link.externalBook.id or "rId1"
    wb.save(destino)
    return destino


def main():
    pdfs = sorted(ENTRADA.glob("*.pdf"))
    planilhas = sorted(ENTRADA.glob("*.xlsx"))
    if not pdfs or not planilhas:
        print("Precisa de ao menos 1 PDF e 1 .xlsx em", ENTRADA)
        return
    processar_lote(pdfs, planilhas[0])


if __name__ == "__main__":
    main()
