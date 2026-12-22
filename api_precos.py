"""Porta de entrada para o n8n. Rode com: python api_precos.py

Só atende este computador (127.0.0.1). Lê a tabela, guarda na pasta "tabelas" e recebe as respostas.
"""
import csv
import os
import time

import uvicorn
from fastapi import FastAPI, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from pydantic import BaseModel

import leitor_de_precos as leitor

SITE = os.environ.get("ENDERECO_SITE", "http://localhost:8501")
app = FastAPI(title="Leitor de tabelas de preço")


class Decisao(BaseModel):
    chave: str
    preco: float | None = None
    quem: str = "n8n"


def resumo(codigo: str, nova: bool) -> dict:
    nome, _, leitura = leitor.abrir_tabela(codigo)
    respondidas = leitor.ler_decisoes(codigo)
    atencao = [{"tabela": codigo, "chave": i.chave, "produto": i.produto, "variacao": i.variacao,
                "impresso": i.texto_preco, "sugestao": i.sugestao, "motivo": " ".join(i.motivos)}
               for i in leitura.itens if i.situacao == leitor.ATENCAO and i.chave not in respondidas]
    novo = leitura.formato_status == "sugerido"
    conferir = sum(i.situacao == leitor.CONFERIR and i.chave not in respondidas for i in leitura.itens)
    andamento = [f"{len(atencao)} preço(s) suspeito(s) esperando resposta" if atencao else "Nenhum preço suspeito esperando resposta",
                 f"{conferir} para olhar no site" if conferir else "nada mais para conferir"]
    if novo:
        andamento.insert(0, "Formato novo: confirme as colunas no site")
    return {"tabela": codigo, "nova": nova, "arquivo": nome, "fornecedor": leitura.fornecedor, "numero": leitura.numero,
            "vale_a_partir_de": f"{leitura.vigencia:%d/%m/%Y}" if leitura.vigencia else None,
            "resultado": leitor.resultado(leitura), "linhas": len(leitura.itens),
            "conferir": conferir, "andamento": "; ".join(andamento) + ".",
            "formato_novo": leitura.formato_status == "sugerido", "tem_atencao": bool(atencao), "atencao": atencao, "avisos": leitura.avisos, "historico": leitura.historico, "avisos_ia": leitura.avisos_ia,
            "link": f"{SITE}/?tabela={codigo}"}


def registrar(linha: dict) -> None:
    """Um registro por tabela lida: é daqui que saem os números de antes e depois."""
    arquivo = leitor.PASTA_TABELAS / "registro.csv"
    novo = not arquivo.exists()
    with open(arquivo, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, linha, delimiter=";")
        if novo:
            w.writeheader()
        w.writerow(linha)


def processar_arquivo(nome: str, pdf: bytes) -> dict:
    codigo, inicio = leitor.codigo_da_tabela(pdf), time.time()
    try:
        return resumo(codigo, nova=False)          # mesmo arquivo de novo: não lê nem cria outra tabela
    except KeyError:
        pass
    leitura = leitor.ler_qualquer(pdf)
    if not leitura.itens:
        raise HTTPException(422, "Não reconheci preços nesta tabela. Uma pessoa precisa olhar.")
    leitor.comparar_com_historico(leitura, codigo)
    try:
        leitor.validar_com_ia(leitura, pdf)
    except leitor.IAIndisponivel:
        pass                                       # a tabela segue conferida só pelas regras
    leitor.guardar_tabela(pdf, nome, leitura)
    r = resumo(codigo, nova=True)
    registrar({"quando": time.strftime("%d/%m/%Y %H:%M"), "tabela": codigo, "fornecedor": r["fornecedor"],
               "linhas": r["linhas"], "conferir": r["conferir"], "atencao": len(r["atencao"]),
               "segundos": round(time.time() - inicio, 1)})
    return r


@app.post("/tabelas")
async def receber(arquivo: UploadFile) -> dict:
    pdf = await arquivo.read()
    if not pdf.startswith(b"%PDF"):
        raise HTTPException(415, f"Não sei ler o arquivo '{arquivo.filename}'. Uma pessoa precisa olhar.")
    try:
        return await run_in_threadpool(processar_arquivo, arquivo.filename or "tabela.pdf", pdf)
    except HTTPException:
        raise
    except Exception as erro:
        raise HTTPException(422, f"Não consegui abrir este PDF ({type(erro).__name__}).") from erro


@app.get("/tabelas/{codigo}")
def situacao(codigo: str) -> dict:
    try:
        return resumo(codigo, nova=False)
    except KeyError:
        raise HTTPException(404, "Tabela não encontrada.") from None


@app.post("/tabelas/{codigo}/decisoes")
def decidir(codigo: str, d: Decisao) -> dict:
    try:
        leitor.decidir(codigo, d.chave, d.preco, d.quem)
        return resumo(codigo, nova=False)
    except KeyError:
        raise HTTPException(404, "Tabela ou preço não encontrado.") from None


if __name__ == "__main__":
    uvicorn.run(app, host="127.0.0.1", port=8000)
