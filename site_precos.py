"""Site do leitor de tabelas de preço. Rode com: streamlit run site_precos.py

Toda a leitura e as regras estão em leitor_de_precos.py. Aqui só tem tela.
"""
import io
from collections import Counter
from pathlib import Path

import streamlit as st

import leitor_de_precos as leitor
from leitor_de_precos import ATENCAO, CONFERIR, reais

LIMITE_DIARIO_IA = 40          # chamadas ao vivo somando todos os visitantes

st.set_page_config(page_title="Leitor de tabelas de preço", page_icon="🪑", layout="centered")

try:
    st.secrets.to_dict()       # no Streamlit Cloud, isto põe os Secrets nas variáveis de ambiente
except FileNotFoundError:
    pass                       # sem Secrets: o site funciona, só não consulta a IA


@st.cache_data(show_spinner=False, max_entries=200)
def recorte(pdf: bytes, chave: str, _item):
    return leitor.recortar(pdf, _item)


@st.cache_resource
def contador_ia() -> Counter:
    return Counter()


def ler_e_comparar(pdf: bytes, formato: dict | None = None):
    """No site público a pasta de tabelas é vazia, então não há histórico nem nada é guardado."""
    hoje, usadas = leitor.date.today(), contador_ia()
    leitura = leitor.ler_qualquer(pdf, formato, so_cache=usadas[hoje] >= LIMITE_DIARIO_IA)
    usadas[hoje] += leitura.chamadas_ia
    if leitor.PASTA_TABELAS.exists():
        leitor.comparar_com_historico(leitura, leitor.codigo_da_tabela(pdf))
    return leitura


def validar(leitura, pdf: bytes, ao_vivo: bool):
    """Devolve a leitura com os avisos da IA, ou o motivo de a IA não ter respondido."""
    hoje, usadas = leitor.date.today(), contador_ia()
    copia = leitor.deepcopy(leitura)
    try:
        with st.spinner("Lendo a tabela..."):
            leitor.validar_com_ia(copia, pdf, ao_vivo=ao_vivo, so_cache=usadas[hoje] >= LIMITE_DIARIO_IA)
        usadas[hoje] += copia.chamadas_ia - leitura.chamadas_ia
        return copia, ""
    except leitor.IAIndisponivel as erro:
        return copia, str(erro)


def abrir(nome: str, pdf: bytes, formato: dict | None = None, codigo: str = ""):
    """Lê o arquivo e recomeça a conferência."""
    try:
        with st.spinner("Lendo a tabela..."):
            leitura = ler_e_comparar(pdf, formato)
    except Exception:
        st.error("Não consegui abrir este PDF. Confira se ele abre no seu computador e se não tem senha.")
        return
    if not leitura.itens:
        st.error("Não reconheci preços nesta tabela. " + " ".join(leitura.avisos))
        return
    lida, erro = validar(leitura, pdf, ao_vivo=False)
    if codigo:
        leitor.guardar_tabela(pdf, nome, lida)
    st.session_state.tabela = {"nome": nome, "pdf": pdf, "crua": leitura, "leitura": lida, "erro_ia": erro,
                               "codigo": codigo}
    st.session_state.decisoes = {}


def abrir_por_link(codigo: str):
    """Tabela que o n8n já leu e guardou: abre pronta, com o que já foi respondido."""
    try:
        nome, pdf, leitura = leitor.abrir_tabela(codigo)
    except KeyError:
        st.error("Esta tabela não foi encontrada neste computador. Confira o link ou envie o PDF abaixo.")
        return
    crua = leitor.deepcopy(leitura)
    crua.avisos_ia, crua.ia = [], ""
    st.session_state.tabela = {"nome": nome, "pdf": pdf, "crua": crua, "leitura": leitura, "codigo": codigo,
                               "erro_ia": "" if leitura.ia else "não foi consultada quando a tabela chegou"}


def decidir(chave: str, preco=None, desfazer: bool = False):
    """Tabela vinda do n8n grava na pasta; tabela enviada aqui fica só nesta visita."""
    codigo = st.session_state.tabela.get("codigo")
    if codigo:
        leitor.decidir(codigo, chave, preco, "site", desfazer)
    elif desfazer:
        del st.session_state.decisoes[chave]
    else:
        st.session_state.decisoes[chave] = {"preco": preco, "quem": "site"}


def mostrar_formato(leitura, tabela: dict):
    """O que o programa entendeu de cada coluna. Em formato novo, uma pessoa confirma antes de os preços valerem."""
    if not leitura.formato:
        return
    novo = leitura.formato_status == "sugerido"
    if novo:
        st.subheader("Formato novo: confirme as colunas")
        quem = "A IA sugeriu" if leitura.chamadas_ia else "O programa sugeriu"
        st.write(f"{quem} o que cada coluna significa. Corrija o que estiver errado e confirme. "
                 "As próximas tabelas com estes títulos serão lidas direto.")
    caixa = st.container(border=True) if novo else st.expander("Como o programa entendeu as colunas")
    with caixa:
        nomes = leitor.NOMES_DOS_PAPEIS
        tabela_editada = st.data_editor(
            [{"Coluna": t, "Exemplos": ", ".join(d["amostra"]), "Significa": nomes[d["papel"]]}
             for t, d in leitura.formato.items()],
            hide_index=True, width="stretch", disabled=["Coluna", "Exemplos"], key=f"formato{len(tabela['pdf'])}{novo}",
            column_config={"Significa": st.column_config.SelectboxColumn(options=list(nomes.values()), required=True)})
        if st.button("Confirmar formato" if novo else "Aplicar mudanças", type="primary" if novo else "secondary"):
            papel = {v: k for k, v in nomes.items()}
            papeis = {linha["Coluna"]: papel[linha["Significa"]] for linha in tabela_editada}
            if "preco" not in papeis.values() or not {"produto", "codigo"} & set(papeis.values()):
                st.error("Marque pelo menos uma coluna como Preço e uma como Produto ou Código.")
                return
            if leitor.PASTA_TABELAS.exists():
                leitor.guardar_formato(leitura, papeis)
            abrir(tabela["nome"], tabela["pdf"], {leitor.normalizar(t): p for t, p in papeis.items()}, tabela["codigo"])
            st.rerun()


def planilha(leitura, nome: str) -> bytes:
    buf = io.BytesIO()
    leitor.gravar(leitura, buf, nome)
    return buf.getvalue()


def cartao(item, pdf: bytes):
    """Um preço para conferir: trecho do PDF, motivo e resposta."""
    decisoes = st.session_state.decisoes
    with st.container(border=True):
        st.markdown(f"**{item.produto}** · {item.variacao}")
        imagem = recorte(pdf, item.chave, item)
        if imagem:
            st.image(imagem, width="stretch" if item.cabecalho else 420)
        st.caption(" ".join(item.motivos))
        if item.chave in decisoes:
            preco, quem = decisoes[item.chave]["preco"], decisoes[item.chave]["quem"]
            a, b = st.columns([4, 1], vertical_alignment="center")
            a.markdown(f":green[**Aprovado:** {reais(preco).replace('$', chr(92) + '$') if preco else 'sem preço'}] · por {quem}")
            if b.button("Desfazer", key=f"d{item.chave}", width="stretch"):
                decidir(item.chave, desfazer=True)
                st.rerun()
            return
        a, b = st.columns([3, 1], vertical_alignment="bottom")
        sugerido = item.preco if item.preco is not None else item.sugestao
        valor = a.number_input("Preço certo (R$)" if item.situacao == ATENCAO else "Preço (R$)", min_value=0.0,
                               value=sugerido, step=10.0, format="%.2f", key=f"v{item.chave}",
                               placeholder="Deixe vazio se não houver preço")
        if b.button("Aprovar", key=f"a{item.chave}", type="primary", width="stretch"):
            decidir(item.chave, valor or None)
            st.rerun()


# ------------------------------------------------------------------ tela

st.title("Leitor de tabelas de preço")
st.write("Envie a tabela do fornecedor em PDF, no formato que ele usa. O programa lê os preços, confere e separa o que precisa de uma pessoa.")

codigo = st.query_params.get("tabela")
if codigo and st.session_state.get("link_aberto") != codigo:
    st.session_state.link_aberto = codigo
    abrir_por_link(codigo)

with st.container(border=True):
    arquivo = st.file_uploader("Tabela do fornecedor (PDF)", type="pdf", max_upload_size=10)
    if arquivo and st.session_state.get("ultimo_envio") != arquivo.file_id:
        st.session_state.ultimo_envio = arquivo.file_id
        abrir(arquivo.name, arquivo.getvalue())
    st.caption("Demonstração pública: use só tabelas fictícias. Trechos do arquivo podem ser enviados a um serviço de IA.")

tabela = st.session_state.get("tabela")
if not tabela:
    st.stop()

leitura, pdf = tabela["leitura"], tabela["pdf"]
if tabela.get("codigo"):
    st.session_state.decisoes = leitor.ler_decisoes(tabela["codigo"])
decisoes = st.session_state.decisoes
fila = sorted((i for i in leitura.itens if i.situacao in (ATENCAO, CONFERIR)), key=lambda i: i.situacao != ATENCAO)
atencao = [i for i in fila if i.situacao == ATENCAO]
faltam = [i for i in fila if i.chave not in decisoes]
com_preco = sum(i.preco is not None for i in leitura.itens)

st.header(leitura.fornecedor or tabela["nome"])
vigencia = f"Vale a partir de {leitura.vigencia:%d/%m/%Y}." if leitura.vigencia else "Data de início não encontrada."
st.write(f"Tabela nº {leitura.numero}. {vigencia}" if leitura.numero else vigencia)
if leitura.vigencia and leitura.vigencia > leitor.date.today():
    st.info("Esta tabela ainda não está valendo. Os preços atuais continuam até a data acima.",
            icon=":material/event:")

a, b, c = st.columns(3)
a.metric("Preços preenchidos sozinhos", com_preco)
b.metric("Retidos por suspeita", len(atencao))
c.metric("Falta conferir", len(faltam))
for aviso in leitura.avisos:
    st.warning(aviso)
for linha in leitura.historico:
    st.caption(linha)

mostrar_formato(leitura, tabela)

if tabela["erro_ia"]:
    st.warning(f"Validação por IA indisponível agora: {tabela['erro_ia']}. Os preços foram conferidos pelas regras.")
with st.expander(f"O que a tabela diz além dos preços ({len(leitura.avisos_ia)})"):
    if not leitura.avisos_ia and not tabela["erro_ia"]:
        st.write("A IA não encontrou nenhuma condição que o programa tenha deixado passar.")
    for aviso in leitura.avisos_ia:
        with st.container(border=True):
            st.markdown(f"**{aviso['impacto']}**".replace("$", "\\$"))
            st.caption(f"Na tabela: “{aviso['frase']}”".replace("$", "\\$"))
    x, y = st.columns([3, 1], vertical_alignment="center")
    if leitura.ia:
        x.caption(f"{leitura.ia}. A IA avisa e confirma leitura, mas nunca escolhe preço.")
    if y.button("Rodar ao vivo", icon=":material/refresh:", width="stretch"):
        nova, erro = validar(tabela["crua"], pdf, ao_vivo=True)
        if erro:
            st.toast(f"IA indisponível: {erro}.")
        else:
            tabela.update(leitura=nova, erro_ia="")
            st.rerun()

st.subheader("Para conferir")
if fila:
    st.progress(1 - len(faltam) / len(fila), text=f"{len(fila) - len(faltam)} de {len(fila)} conferidos")
for item in fila:
    cartao(item, pdf)

st.subheader("Baixar a planilha")
revisada = leitor.aplicar_decisoes(leitura, {k: d["preco"] for k, d in decisoes.items()})
nome = Path(tabela["nome"]).stem
xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
a, b = st.columns(2)
a.download_button("Planilha revisada", planilha(revisada, tabela["nome"]), f"{nome}_revisada.xlsx", xlsx,
                  type="primary", width="stretch", disabled=not decisoes, icon=":material/download:",
                  help="Com os preços que você aprovou acima.")
b.download_button("Planilha automática", planilha(leitura, tabela["nome"]), f"{nome}_automatica.xlsx", xlsx,
                  width="stretch", icon=":material/download:", help="Como o programa gerou, sem nenhum ajuste.")

with st.expander("Ver todos os preços"):
    st.dataframe([{"Produto": i.produto, "Variação": i.variacao, "Preço": i.preco, "Situação": i.situacao,
                   "Válido até": i.valido_ate} for i in revisada.itens], hide_index=True, width="stretch",
                 column_config={"Preço": st.column_config.NumberColumn(format="R$ %.2f"),
                                "Válido até": st.column_config.DateColumn(format="DD/MM/YYYY")})
