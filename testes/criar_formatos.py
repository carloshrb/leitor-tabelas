"""Cria tabelas FICTÍCIAS de outros fornecedores, com desenhos bem diferentes, para testar a leitura."""
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

PASTA = Path(__file__).with_name("formatos")
S = getSampleStyleSheet()
AVISO = "Tabela fictícia, criada para testar o leitor. Nenhum dado é real."


def tabela(dados, larguras, direita=(), centro=(), grade=False):
    estilo = [("FONTSIZE", (0, 0), (-1, -1), 9), ("BOTTOMPADDING", (0, 0), (-1, -1), 7), ("LINEBELOW", (0, 0), (-1, 0), 1, colors.black)]
    estilo += [("ALIGN", (c, 0), (c, -1), "RIGHT") for c in direita] + [("ALIGN", (c, 0), (c, -1), "CENTER") for c in centro]
    if grade:
        estilo.append(("GRID", (0, 0), (-1, -1), 0.5, colors.grey))
    return Table(dados, larguras, style=TableStyle(estilo), hAlign="LEFT")


def salvar(nome, partes, tamanho=A4):
    SimpleDocTemplate(str(PASTA / nome), pagesize=tamanho, leftMargin=40, rightMargin=40, topMargin=40).build(
        partes + [Spacer(1, 20), Paragraph(AVISO, S["Normal"])])


def main():
    PASTA.mkdir(exist_ok=True)
    # A: códigos só de números, outros títulos, um preço por linha com R$, colunas que não são preço
    salvar("a_lista_simples.pdf", [
        Paragraph("Marcenaria Exemplo A", S["Title"]), Paragraph("Lista de preços válida a partir de 01/02/2027", S["Normal"]),
        Paragraph("CNPJ 11.111.111/0001-11", S["Normal"]), Spacer(1, 14),
        tabela([["Ref.", "Descrição", "Cor", "Dimensões", "Qtd. mín.", "Valor unitário"],
                ["10234", "Mesa Lisboa", "Natural", "160x90x75", "1", "R$ 4.320,00"],
                ["10235", "Mesa Lisboa", "Ebanizado", "160x90x75", "1", "R$ 4.580,00"],
                ["10310", "Banco Porto", "Natural", "120x35x45", "2", "R$ 980,00"],
                ["10311", "Banco Porto", "Ebanizado", "120x35x45", "2", "R$ 1.040,00"],
                ["10420", "Estante Braga", "Natural", "90x35x180", "1", "sob consulta"]],
               [55, 110, 80, 90, 65, 100], direita=[5], centro=[4])])
    # B: sem código, nome do produto como título da seção, colunas de preço com nome de tecido, preço centralizado
    linhas = {"Sofá Alfa": [("2 lugares", 5000), ("3 lugares", 6400), ("Chaise", 7300)],
              "Poltrona Beta": [("Fixa", 2100), ("Giratória", 2480)], "Puff Gama": [("Pequeno", 700), ("Grande", 960)]}
    partes = [Paragraph("Estofados Exemplo B", S["Title"]), Paragraph("Vigência: 15/01/2027", S["Normal"]), Spacer(1, 10)]
    br = lambda v: f"{v:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    for nome, itens in linhas.items():
        partes += [Paragraph(nome, S["Heading2"]),
                   tabela([["Tamanho", "Algodão", "Veludo", "Linho"]] +
                          [[t, br(p), br(p * 1.12), br(p * 1.2)] for t, p in itens], [120, 90, 90, 90], centro=[1, 2, 3], grade=True)]
    salvar("b_por_secao.pdf", partes)
    # C: títulos que ninguém adivinha: precisa de confirmação
    salvar("c_titulos_estranhos.pdf", [
        Paragraph("Design Exemplo C", S["Title"]), Paragraph("Tabela n. 8, em vigor desde 10/01/2027", S["Normal"]), Spacer(1, 14),
        tabela([["Família", "Pos.", "Execução", "NAT", "LAC", "Frete SP"],
                ["Aparador Um", "A1", "Baixo", "3.200,00", "3.650,00", "180,00"],
                ["Aparador Um", "A2", "Alto", "3.900,00", "4.440,00", "180,00"],
                ["Buffet Dois", "B1", "Baixo", "5.100,00", "5.810,00", "240,00"],
                ["Buffet Dois", "B2", "Alto", "5.900,00", "6.720,00", "240,00"],
                ["Rack Três", "C1", "Baixo", "2.700,00", "3.070,00", "150,00"]],
               [120, 45, 80, 80, 80, 80], direita=[3, 4, 5])], landscape(A4))
    # D: texto corrido, sem tabela nenhuma
    salvar("d_texto_corrido.pdf", [
        Paragraph("Ateliê Exemplo D", S["Title"]), Paragraph("Preços a partir de 05/01/2027", S["Normal"]), Spacer(1, 14)] + [
        Paragraph(t, S["Normal"]) for t in [
            "A cadeira Lua, em carvalho, sai por R$ 1.450,00. Na versão com palhinha, o preço é R$ 1.720,00.",
            "Já a mesa Sol tem dois tamanhos: a redonda de 110 cm custa R$ 5.600,00 e a de 130 cm custa R$ 6.350,00.",
            "O banco Mar é vendido somente sob consulta."]])


if __name__ == "__main__":
    main()
