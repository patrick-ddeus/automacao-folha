import datetime
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest

import main
from main import hhmm, ler_pdf, mesmo_nome, nome_da_linha, norm, processar, valor_hora

if not Path("testes").is_dir():  # os arquivos de teste são dados reais e não ficam no git
    pytest.skip("pasta testes/ ausente (veja o README)", allow_module_level=True)

PDF = "testes/ALAN SALES GOMES JUNIOR.pdf"
XLSX = "testes/FOLHA DE PAGAMENTO - OUTUBRO CLEO.xlsx"
CARTAO = ler_pdf(PDF)[0]


def test_pdf():
    (nome, mes, ano, upsea, h), = ler_pdf(PDF)
    assert (nome, mes, ano, upsea) == ("ALAN SALES GOMES JUNIOR", "OUTUBRO", 2026, True)
    assert h["EX70%"] == hhmm("14:59") and h["EX100%"] == 0


@pytest.fixture(autouse=True)
def salarios(tmp_path, monkeypatch):
    """Arquivo de salários próprio do teste, para não depender do que for editado no real."""
    s = openpyxl.Workbook()
    for linha in (["NOME", "SALÁRIO BASE", "VALE A PARTIR DE"],
                  ["ALAN SALES GOMES JUNIOR", 3258.20, "05/2026"],
                  ["ALAN SALES GOMES JUNIOR", 3698.20, datetime.date(2026, 8, 1)],
                  ["ALAN SALES GOMES JUNIOR", 9999.00, "11/2026"]):
        s.active.append(linha)
    s.save(tmp_path / "salarios.xlsx")
    monkeypatch.setattr(main, "SALARIOS", tmp_path / "salarios.xlsx")


def test_salario_vigente_na_competencia():
    nome = "ALAN SALES GOMES JUNIOR"
    assert valor_hora(nome, 2026, 10) == (3698.20 / 220, (2026, 8))  # ignora o de 11/2026
    assert valor_hora(nome, 2026, 7) == (3258.20 / 220, (2026, 5))  # mês antigo, salário antigo
    assert valor_hora(nome, 2026, 4) is None
    assert valor_hora("OUTRA PESSOA", 2026, 10) is None


@pytest.fixture(scope="module")
def wb():
    return openpyxl.load_workbook(XLSX)


def test_bloco_na_aba_existente(wb):
    ant = wb["OUTUBRO EXTRAS"].max_row
    assert processar(wb, CARTAO).startswith("[OK]")
    ex = wb["OUTUBRO EXTRAS"]
    f = wb["OUTUBRO UPSEA"]["E2"].value  # tinha 1850 digitado: mantém e soma o link
    assert f.startswith("=1850+'OUTUBRO EXTRAS'!E")
    tot = int(f.rsplit("!E", 1)[1])
    assert tot > ant and ex[f"E{tot}"].value == f"=SUM(C{tot - 1}:D{tot - 1})"  # só EX70%: 1 linha de horas
    assert ex[f"C{tot - 1}"].value == f"=(899/60)*1.8*E{tot - 3}"  # 14:59 a 80%
    assert processar(wb, CARTAO).startswith("[PULOU]")  # não duplica


def test_cria_aba_extras_do_mes():
    wb = openpyxl.load_workbook(XLSX)
    del wb["OUTUBRO EXTRAS"]  # mês atual ainda sem aba
    assert processar(wb, CARTAO).startswith("[OK]")
    assert wb.sheetnames.index("OUTUBRO EXTRAS") == wb.sheetnames.index("OUTUBRO UPSEA") + 1
    assert round(wb["OUTUBRO EXTRAS"]["E1"].value, 2) == 16.81


def test_nome_com_numero_da_folha_por_cima():
    assert nome_da_linha("ALEXANDRE OLIVEIRA DOS SANT4O1S1") == "ALEXANDRE OLIVEIRA DOS SANTOS"
    assert nome_da_linha("FAGNER FERNANDO DE BRITTO F1R2E5ITAS TERÇA 08:00 12:00") == \
        "FAGNER FERNANDO DE BRITTO FREITAS"
    assert nome_da_linha("QUARTA 08:00 12:00 13:00 18:00") is None


def test_mesmo_nome():
    igual = lambda a, b: mesmo_nome(norm(a), norm(b))
    assert igual("ALEXANDRE OLIVEIRA DOS SANTOS", "ALEXANDRE DE OLIVEIRA DOS SANTOS")
    assert igual("AMANDA DE AGUIAR ESTEVES BOMFIM", "AMANDA ESTEVES BOMFIM")
    assert not igual("BRUNO IBRAHIN SILVA", "BRUNO IBRAHIM SILVA")
    assert not igual("CLAUDIO FELIPE DA SILVA RODRIGUES", "CLAUDIO RODRIGUES")


def test_aba_upsea_com_nome_digitado_errado():
    wb = openpyxl.Workbook()
    for n in ("NOVEMBRO", "NOVEBRO UPSEA"):
        wb.create_sheet(n)
    assert main.aba_upsea(wb, "NOVEMBRO") == "NOVEBRO UPSEA"
    main.aba_extras(wb, "NOVEMBRO")
    assert wb.sheetnames[-1] == "NOVEMBRO EXTRAS"


def test_vinculos_externos_continuam_validos(tmp_path):
    """Sem isso o Excel recusa a planilha gerada."""
    z = zipfile.ZipFile(main.processar_lote([PDF], XLSX, saida=tmp_path, log=lambda _: None))
    links = [n for n in z.namelist() if re.fullmatch(r"xl/externalLinks/externalLink\d+\.xml", n)]
    assert links
    for n in links:
        usado = re.search(rb'externalBook[^>]*?:id="(\w+)"', z.read(n)).group(1)
        rels = z.read(n.replace("externalLinks/", "externalLinks/_rels/", 1) + ".rels")
        assert b'Id="%s"' % usado in rels


def test_bloco_novo_tem_a_formatacao_dos_outros_meses():
    wb = openpyxl.load_workbook(XLSX)
    del wb["OUTUBRO EXTRAS"]
    assert processar(wb, CARTAO).startswith("[OK]")
    ex = wb["OUTUBRO EXTRAS"]
    assert ex["A1"].fill.fill_type == "solid" and ex["A1"].font.b  # faixa do nome
    assert "A1:D1" in [str(m) for m in ex.merged_cells.ranges]
    assert ex["C2"].number_format == "0%" and ex["A2"].border.bottom.style  # cabeçalho
    assert "R$" in ex["C3"].number_format


def test_pdf_com_varios_funcionarios():
    cartoes = ler_pdf("testes/varios.pdf")
    assert len(cartoes) == 54 and len({c[0] for c in cartoes}) == 54
    por_nome = {c[0]: c for c in cartoes}
    assert por_nome["LUIZ CARLOS GONÇALVES SOARES"][3] is False  # C&L, não UPSEA
    assert por_nome["GRACILIANO GOUVEIA TAVARES MARTINS"][3] is True  # nº da folha por cima do nome
    assert round(por_nome["ISAEL DOMINGUES CRESCENCIO BARCELOS"][4]["EX100%"], 2) == 45.13


def test_nome_completo_ganha_de_linha_abreviada():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "NOVEMBRO UPSEA"
    for linha in (["QUANT", "FUNCIONÁRIO", "HORAS EXTRAS"], [1, "LUCIANO LECHAR NOGUEIRA"], [None, "LUCIANO LECHAR"]):
        ws.append(linha)
    msg = processar(wb, ("LUCIANO LECHAR NOGUEIRA", "NOVEMBRO", 2026, True, {"EX70%": 1.0}))
    assert "linhas com esse nome" not in msg  # achou a linha certa (e parou por falta de salário)
