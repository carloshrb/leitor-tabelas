"""Rode com: python -m pytest -q"""
import copy
import csv
import json
import re
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pytest

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))
import leitor_de_precos as leitor  # noqa: E402
from leitor_de_precos import ATENCAO, CONFERIR, NAO_OFERECIDO, SEM_PRECO, Item, interpretar, ler_preco  # noqa: E402

PDF = str(RAIZ / "Case_IA_Tabela_de_Precos_Exemplo.pdf")
GABARITO = list(csv.DictReader(open(RAIZ / "testes/gabarito.csv", encoding="utf-8"), delimiter=";"))


@pytest.fixture(scope="module")
def leitura():
    return leitor.ler(PDF)


def achar(leitura, codigo, acabamento):
    return [i for i in leitura.itens if (i.codigo, i.acabamento) == (codigo, acabamento)]


def test_leitura_igual_ao_gabarito(leitura):
    """Compara o que está impresso, antes de qualquer correção."""
    lido = {(i.codigo, i.acabamento): (i.produto, i.preco if i.preco else i.texto_preco) for i in leitura.itens}
    certo = {}
    for g in GABARITO:
        v = {"-": "—", "consulta": "sob consulta"}.get(g["impresso"]) or float(g["impresso"])
        certo[g["codigo"], g["acabamento"]] = (g["produto"], v)
    assert len(leitura.itens) == len(certo) == 104
    assert lido == certo
    assert leitura.avisos == []


def test_regras(leitura):
    l = leitor.processar(copy.deepcopy(leitura))
    jat = achar(l, "JAT-02", "Grade 2")[0]
    assert (jat.situacao, jat.preco, jat.preco_impresso, jat.sugestao) == (ATENCAO, None, 1389, 13890)
    assert [i for i in l.itens if i.situacao == ATENCAO] == [jat]
    cam = achar(l, "CAM-01", "Couro")[0]
    assert (cam.preco, cam.situacao) == (7940, leitor.AJUSTADO)
    assert achar(l, "CAM-01", "Grade 4")[0].situacao == NAO_OFERECIDO
    assert achar(l, "IPE-01", "Couro")[0].situacao == SEM_PRECO
    assert achar(l, "QUA-45", "Travertino")[0].valido_ate == date(2027, 3, 31)
    promo, = achar(l, "ALE-65", "Freijó")                      # uma linha só, com a explicação escrita
    assert (promo.preco, promo.valido_ate, promo.preco_depois) == (1390, date(2027, 1, 31), 1650)
    assert promo.motivos == ["Promoção válida até 31/01/2027. Depois, volta a R$ 1.650,00."]


def test_preco():
    assert ler_preco("R$ 12.950,00") == 12950
    assert ler_preco("2.350") == 2350
    assert ler_preco("180") is None and ler_preco("sob consulta") is None


def test_ocr_ausente_nao_some_em_silencio(monkeypatch):
    def falha(*a, **k):
        raise RuntimeError
    monkeypatch.setattr(leitor, "palavras_do_ocr", falha)
    l = leitor.ler(PDF)
    assert len(l.itens) == 97 and "NENHUM item" in l.avisos[0]


def test_erros_novos_sao_barrados(leitura):
    """Estraga preços certos de jeitos que nenhuma regra prevê pelo nome."""
    l = copy.deepcopy(leitura)
    alvo = achar(l, "PER-02", "Grade 3")[0]
    alvo.preco = 1292.0                                  # perdeu um dígito
    outro = achar(l, "SEI-01", "Couro")[0]
    outro.preco = 20100.0                                # ganhou um dígito
    leitor.processar(l)
    assert (alvo.situacao, alvo.preco, alvo.sugestao) == (ATENCAO, None, 12920)
    assert (outro.situacao, outro.preco, outro.sugestao) == (ATENCAO, None, 2010)
    letra = interpretar(Item(1, "OCR", "XXX-01", "X", "", "Grade 1", "", "1.2O0,00"))
    assert letra.situacao == ATENCAO


def simular(resposta):
    def perguntar(texto, imagens, cfg, listas):
        perguntar.chamadas += 1
        assert "módulos vendidos à parte" in texto and "Cadeira" in texto
        assert not re.search(r"\d\.\d{3},\d{2}", texto.split("Correções desta edição (valem")[0].split("TEXTO DA TABELA")[1])
        assert len(imagens) == 2 and all(i[:4] == b"\x89PNG" for i in imagens)   # Jatobá e página 5
        return resposta, {}
    perguntar.chamadas = 0
    return perguntar


def test_ia_so_avisa_e_usa_cache(leitura, tmp_path, monkeypatch):
    monkeypatch.setattr(leitor, "ARQUIVO_CACHE", tmp_path / "cache.json")
    pdf = Path(PDF).read_bytes()
    base = leitor.processar(copy.deepcopy(leitura))
    ids = {i.chave.rsplit("|", 1)[0]: n for n, i in enumerate(leitor.duvidosos(base), 1)}
    ia = simular({"avisos": [{"frase": "Modular; módulos vendidos à parte", "impacto": "O preço é de um módulo."},
                             {"frase": "Frete grátis para todo o Brasil", "impacto": "Inventado."}],
                  "releituras": [{"id": ids["JAT-02|Grade 2"], "impresso": "1.389,00"},
                                 {"id": ids["JUC-01|Couro"], "impresso": "7.850,00"}, {"id": 99, "impresso": "1,00"}]})
    l = copy.deepcopy(base)
    leitor.validar_com_ia(l, pdf, perguntar=ia)
    assert [a["frase"] for a in l.avisos_ia] == ["Modular; módulos vendidos à parte"]      # frase inventada cai fora
    jat, cal = achar(l, "JAT-02", "Grade 2")[0], achar(l, "JUC-01", "Couro")[0]
    assert (jat.situacao, jat.preco) == (ATENCAO, None)                                    # IA não libera preço
    assert (cal.situacao, cal.preco, cal.sugestao) == (ATENCAO, None, 7850)                # divergência vira Atenção
    leitor.validar_com_ia(copy.deepcopy(base), pdf, perguntar=ia)
    assert ia.chamadas == 1                                                                # segunda vez vem do cache
    leitor.validar_com_ia(copy.deepcopy(base), pdf, ao_vivo=True, perguntar=ia)
    assert ia.chamadas == 2


@pytest.mark.parametrize("provedor", ["gemini", "openai"])
def test_conectores(provedor, monkeypatch):
    texto = json.dumps({"avisos": [], "releituras": []})
    respostas = {"gemini": {"candidates": [{"content": {"parts": [{"text": texto}]}}]},
                 "openai": {"choices": [{"message": {"content": texto}}]}}
    monkeypatch.setattr(leitor, "_postar", lambda url, corpo, cab, **k: respostas[provedor])
    cfg = {"provedor": provedor, "modelo": "m", "chave": "k", "url": "http://x/v1"}
    assert leitor.perguntar_ia("oi", [b"x"], cfg)[0] == {"avisos": [], "releituras": []}
    with pytest.raises(leitor.IAIndisponivel):
        leitor.perguntar_ia("oi", [], {**cfg, "chave": ""})


def test_troca_de_modelo(monkeypatch):
    cfg = {"provedor": "gemini", "modelo": "gemini-3.5-flash", "chave": "k", "url": ""}
    ok = {"candidates": [{"content": {"parts": [{"text": '{"avisos": [], "releituras": []}'}]}}]}
    tentados = []

    def google(so_responde, definitivo=False):
        def postar(url, corpo, cab, **k):
            tentados.append(url.split("models/")[1].split(":")[0])
            if tentados[-1] == so_responde:
                return ok
            erro = leitor.IAIndisponivel("limite de uso atingido (HTTP 429)")
            erro.definitivo = definitivo
            raise erro
        tentados.clear()
        leitor.pausados.clear()
        monkeypatch.setattr(leitor, "_postar", postar)
    monkeypatch.setattr(leitor, "_listar_gemini", lambda chave: ["gemini-9-flash"])

    google("gemini-2.5-flash")                                    # os dois primeiros no limite: o terceiro responde
    usado = dict(cfg)
    leitor.perguntar_ia("oi", [], usado)
    assert usado["modelo"] == "gemini-2.5-flash" and len(tentados) == 3
    leitor.perguntar_ia("oi", [], dict(cfg))
    assert len(tentados) == 4                                     # na segunda vez, não insiste nos que falharam

    google("gemini-9-flash")                                      # todos os conhecidos no limite: usa o que o Google listou
    usado = dict(cfg)
    leitor.perguntar_ia("oi", [], usado)
    assert usado["modelo"] == "gemini-9-flash"

    google("nenhum", definitivo=True)                             # chave recusada: para na primeira
    with pytest.raises(leitor.IAIndisponivel):
        leitor.perguntar_ia("oi", [], dict(cfg))
    assert len(tentados) == 1
    leitor.pausados.clear()


def test_quatro_leituras(leitura, monkeypatch):
    l = leitor.processar(copy.deepcopy(leitura))
    pagina5 = {(i.codigo, i.acabamento): i.situacao for i in l.itens if i.pagina == 5}
    assert pagina5.pop(("JUC-01", "Couro")) == CONFERIR                            # 14% fora do padrão
    assert pagina5.pop(("JUC-01", "Grade 4")) == NAO_OFERECIDO
    assert set(pagina5.values()) == {"OK"} and len(pagina5) == 5

    # uma das quatro lê 3.730,00 no lugar de 3.780,00: fica retido, e só esse vai para a IA
    original = leitor.ler_imagem

    def uma_erra(imagem, dpi, trato=""):
        palavras = original(imagem, dpi, trato)
        for p in palavras:
            if trato == "contraste" and p.texto == "3.780,00":
                p.texto = "3.730,00"
        return palavras
    monkeypatch.setattr(leitor, "ler_imagem", uma_erra)
    l = leitor.processar(leitor.ler(PDF))
    cal = achar(l, "CAL-01", "Freijó")[0]
    assert (cal.situacao, cal.preco, cal.sugestao) == (ATENCAO, None, 3780)
    assert cal in leitor.duvidosos(l) and achar(l, "CAL-01", "Travertino")[0] not in leitor.duvidosos(l)
    n = leitor.duvidosos(l).index(cal) + 1
    leitor.aplicar_ia(l, {"avisos": [], "releituras": [{"id": n, "impresso": "3.780,00"}]})
    assert (cal.situacao, cal.preco) == (CONFERIR, 3780)                           # a IA desempata, a pessoa olha


def test_pagina_ruim_nao_aprova_nada(monkeypatch):
    original = leitor.ler_imagem

    def borrada(imagem, dpi, trato=""):
        palavras = original(imagem, dpi, trato)
        for p in palavras:
            if trato == "contraste" and p.texto in ("5.290,00", "5.640,00", "4.250,00"):
                p.texto = "1.111,00"
        return palavras
    monkeypatch.setattr(leitor, "ler_imagem", borrada)
    l = leitor.processar(leitor.ler(PDF))
    assert {i.situacao for i in l.itens if i.pagina == 5} == {ATENCAO, CONFERIR}


def test_decisao_humana(leitura):
    l = leitor.processar(copy.deepcopy(leitura))
    jat = achar(l, "JAT-02", "Grade 2")[0]
    nova = leitor.aplicar_decisoes(l, {jat.chave: 13890.0})
    assert achar(nova, "JAT-02", "Grade 2")[0].preco == 13890 and jat.preco is None
    juc = achar(l, "JUC-01", "Couro")[0]
    assert achar(leitor.aplicar_decisoes(l, {juc.chave: juc.preco}), "JUC-01", "Couro")[0].motivos[-1] == (
        "Conferido por uma pessoa.")


def test_pasta_compartilhada(tmp_path, monkeypatch):
    """O caminho do n8n: envia, responde e o site enxerga a resposta."""
    from fastapi.testclient import TestClient

    import api_precos
    monkeypatch.setattr(leitor, "PASTA_TABELAS", tmp_path)
    monkeypatch.setattr(leitor, "ARQUIVO_CACHE", tmp_path / "cache.json")
    monkeypatch.setattr(leitor, "config_ia", lambda: {"provedor": "gemini", "modelo": "m", "chave": "", "url": ""})
    api, pdf = TestClient(api_precos.app), Path(PDF).read_bytes()
    r = api.post("/tabelas", files={"arquivo": ("t.pdf", pdf)}).json()
    assert r["nova"] and r["resultado"].startswith("99 de 100") and len(r["atencao"]) == 1
    jat = r["atencao"][0]
    d = api.post(f"/tabelas/{r['tabela']}/decisoes", json={"chave": jat["chave"], "preco": 13890, "quem": "Ana"}).json()
    assert not d["tem_atencao"]
    assert leitor.ler_decisoes(r["tabela"])[jat["chave"]]["quem"] == "Ana"
    esperada = leitor.processar(leitor.ler(PDF))
    esperada.historico = r["historico"]
    assert leitor.abrir_tabela(r["tabela"])[2] == esperada                               # vai e volta igual
    assert not api.post("/tabelas", files={"arquivo": ("outro.pdf", pdf)}).json()["nova"]
    assert api.post("/tabelas", files={"arquivo": ("t.docx", b"PK")}).status_code == 415
    assert api.post("/tabelas/..%2F..%2Fetc/decisoes", json={"chave": "x"}).status_code == 404
    assert api.post("/tabelas/naoexiste/decisoes", json={"chave": "x"}).status_code == 404


def test_erro_pequeno(leitura):
    """13.980 no lugar de 13.890 e 8.460 no lugar de 8.640."""
    l = copy.deepcopy(leitura)
    achar(l, "JAT-02", "Grade 2")[0].preco, achar(l, "PER-01", "Grade 1")[0].preco = 13980.0, 8460.0
    leitor.processar(l)
    for c, a, preco in (("JAT-02", "Grade 2", 13980), ("PER-01", "Grade 1", 8460)):
        i = achar(l, c, a)[0]
        assert (i.situacao, i.preco) == (CONFERIR, preco)
    assert sum(i.situacao == CONFERIR for i in l.itens) == 1 + 2                 # nenhum alarme a mais


def test_historico(leitura, tmp_path, monkeypatch):
    """Tabela anterior simulada: tudo 5% mais barato, com uma mesa muito diferente, um item a menos e um a mais."""
    monkeypatch.setattr(leitor, "PASTA_TABELAS", tmp_path)
    atual = leitor.processar(copy.deepcopy(leitura))
    primeira = copy.deepcopy(atual)
    leitor.comparar_com_historico(primeira, "0" * 12)
    assert primeira.historico[0].startswith("Primeira tabela") and primeira.itens == atual.itens

    velha = copy.deepcopy(atual)
    velha.numero, velha.vigencia = "26", date(2026, 7, 1)
    for i in velha.itens:
        i.preco = i.preco and i.preco / 1.05
        i.preco_depois = i.preco_depois and i.preco_depois / 1.05
    achar(velha, "BAS-180", "Nogueira")[0].preco = 5545.0                        # mesa: não tem vizinho de grade
    velha.itens = [i for i in velha.itens if i.codigo != "CAL-01"]
    antiga = copy.deepcopy(velha.itens[0])
    antiga.codigo, antiga.produto = "ZZZ-01", "Banco Antigo"
    velha.itens.append(antiga)
    leitor.guardar_tabela(b"%PDF velha", "26.pdf", velha)

    nova = copy.deepcopy(atual)
    leitor.comparar_com_historico(nova, "0" * 12)
    mudou = [i.codigo for i, j in zip(nova.itens, atual.itens) if i.situacao != j.situacao]
    assert mudou == ["BAS-180"] and achar(nova, "BAS-180", "Nogueira")[0].situacao == CONFERIR
    texto = " ".join(nova.historico)
    assert "subiram 5,0%" in texto and "Calcário (CAL-01)" in texto and "Banco Antigo (ZZZ-01)" in texto

    outra = copy.deepcopy(atual)
    outra.cnpj = "11.111.111/0001-11"                                            # outro fornecedor não se mistura
    leitor.comparar_com_historico(outra, "0" * 12)
    assert outra.historico[0].startswith("Primeira tabela")
    velha_de_novo = copy.deepcopy(velha)
    leitor.guardar_tabela(b"%PDF nova", "27.pdf", atual)
    leitor.comparar_com_historico(velha_de_novo, leitor.codigo_da_tabela(b"%PDF velha"))
    assert any("mais nova" in a for a in velha_de_novo.avisos)


FORMATOS = RAIZ / "testes/formatos"


@pytest.fixture
def pasta_vazia(tmp_path, monkeypatch):
    monkeypatch.setattr(leitor, "PASTA_TABELAS", tmp_path)
    monkeypatch.setattr(leitor, "ARQUIVO_CACHE", tmp_path / "cache.json")


@pytest.mark.parametrize("arquivo, linhas, exemplo", [
    ("a_lista_simples.pdf", 5, ("10311", "Banco Porto", "Ebanizado", 1040.0)),
    ("b_por_secao.pdf", 21, ("", "Poltrona Beta", "Giratória · Linho", 2976.0))])
def test_outros_formatos_sem_ia(arquivo, linhas, exemplo, pasta_vazia):
    l = leitor.ler_qualquer((FORMATOS / arquivo).read_bytes(), usar_ia=False)
    assert len(l.itens) == linhas and not l.avisos and l.formato_status == "reconhecido"
    assert exemplo in {(i.codigo, i.produto, i.variacao, i.preco) for i in l.itens}


def test_formato_novo_confirmado_uma_vez(pasta_vazia):
    pdf = (FORMATOS / "c_titulos_estranhos.pdf").read_bytes()

    def ia(texto, imagens, cfg, listas):
        assert "Execução" in texto and "Aparador Um" in texto and not imagens
        return {"colunas": [{"titulo": "Pos.", "papel": "codigo"}, {"titulo": "Família", "papel": "produto"},
                            {"titulo": "Execução", "papel": "configuracao"}, {"titulo": "Frete SP", "papel": "ignorar"},
                            {"titulo": "Não existe", "papel": "preco"}, {"titulo": "NAT", "papel": "papel errado"}]}, {}
    l = leitor.ler_qualquer(pdf, perguntar=ia)
    assert l.formato_status == "sugerido" and l.chamadas_ia == 1
    assert len(l.itens) == 10 and {i.situacao for i in l.itens} == {CONFERIR}      # nada vale antes de confirmar
    assert (l.itens[0].codigo, l.itens[0].configuracao) == ("A1", "Baixo")

    leitor.guardar_formato(l, {t: d["papel"] for t, d in l.formato.items()})
    depois = leitor.ler_qualquer(pdf, usar_ia=False)                               # mês seguinte: só o código
    assert depois.formato_status == "confirmado" and {i.situacao for i in depois.itens} == {"OK"}
    assert [i.preco for i in depois.itens] == [i.preco for i in l.itens]


def test_sem_tabela_a_ia_transcreve_e_nao_inventa(pasta_vazia):
    pdf = (FORMATOS / "d_texto_corrido.pdf").read_bytes()
    itens = [("Cadeira Lua", "Carvalho", "1.450,00"), ("Cadeira Lua", "Palhinha", "1.720,00"),
             ("Mesa Sol", "110 cm", "5.600,00"), ("Mesa Sol", "130 cm", "6.350,00"),
             ("Banco Mar", "", "sob consulta"), ("Sofá Inventado", "", "9.999,00")]

    def ia(texto, imagens, cfg, listas):
        return {"itens": [{"produto": p, "acabamento": a, "preco": v} for p, a, v in itens]}, {}
    l = leitor.ler_qualquer(pdf, perguntar=ia)
    assert [i.preco for i in l.itens] == [1450, 1720, 5600, 6350, None]            # o inventado caiu fora
    assert all(i.situacao == CONFERIR for i in l.itens) and "1 que não existem" in l.avisos[0]
    sem = leitor.ler_qualquer(pdf, usar_ia=False)
    assert not sem.itens and sem.avisos                                            # sem IA, avisa em vez de calar


def test_planilha(leitura, tmp_path):
    l = leitor.processar(copy.deepcopy(leitura))
    conta = leitor.gravar(l, tmp_path / "s.xlsx", "x.pdf")
    wb = openpyxl.load_workbook(tmp_path / "s.xlsx")
    assert wb.sheetnames == ["Resumo", "Preços", "Ajustes e conferência"]
    assert wb["Preços"].max_row == 105 and wb["Ajustes e conferência"].max_row == 1 + 1 + 1 + 3
    assert [r[3].value for r in wb["Ajustes e conferência"].iter_rows(min_row=2)] == [ATENCAO] + [CONFERIR] + [leitor.AJUSTADO] * 3
    assert sum(conta.values()) == 104
    assert (conta["OK"], conta[leitor.AJUSTADO], conta[CONFERIR]) == (95, 3, 1)
    assert wb["Resumo"]["B1"].value.startswith("99 de 100")
    assert not any(str(c.value).startswith("=") for ws in wb for r in ws for c in r)


@pytest.mark.parametrize("chave, opcao, chamadas", [("k", [], 1), ("", [], 0), ("k", ["--sem-ia"], 0)])
def test_chave_liga_a_ia(chave, opcao, chamadas, tmp_path, monkeypatch, capsys):
    feitas = []

    def gemini(cfg, texto, imagens):
        feitas.append(cfg["modelo"])
        return '{"avisos": [], "releituras": []}', {}
    monkeypatch.setattr(leitor, "ARQUIVO_CACHE", tmp_path / "cache.json")
    monkeypatch.setattr(leitor, "config_ia", lambda: {"provedor": "gemini", "modelo": "m", "chave": chave, "url": ""})
    monkeypatch.setitem(leitor.CONECTORES, "gemini", gemini)
    monkeypatch.setattr("sys.argv", ["leitor", str(PDF), "-o", str(tmp_path / "s.xlsx"), *opcao])
    leitor.main()
    assert len(feitas) == chamadas and (tmp_path / "s.xlsx").exists()
    assert ("sem chave" in capsys.readouterr().out) == (not chave)


def test_resumo_explica_imposto_e_grades(leitura):
    linhas = dict((a, b) for a, b, _ in leitor.sobre_os_precos(leitura))
    assert "sem IPI" in linhas["Imposto"] and linhas["Grade 2"] == "Bouclé e chenille"
    assert linhas["Couro"] == "Couro natural semianilina" and "Freijó" not in linhas


def test_varias_tabelas_ao_mesmo_tempo():
    """Duas pessoas no site, ou dois e-mails juntos, não podem derrubar o programa."""
    from concurrent.futures import ThreadPoolExecutor
    pdfs = [Path(PDF).read_bytes(), (FORMATOS / "a_lista_simples.pdf").read_bytes()] * 2

    def ler_e_recortar(pdf):
        lida = leitor.ler_qualquer(pdf, usar_ia=False)
        assert all(leitor.recortar(pdf, i) is not None for i in lida.itens[:8] if i.caixa)
        return len(lida.itens)
    with ThreadPoolExecutor(4) as fila:
        assert list(fila.map(ler_e_recortar, pdfs)) == [104, 5, 104, 5]
