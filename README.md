# Leitor de tabelas de preço

Lê a tabela de um fornecedor em PDF e gera uma planilha com produto, variação e preço. O que é suspeito não sai preenchido: fica em **Atenção**, com o valor impresso, uma sugestão e o motivo.

**Para testar sem instalar nada:** https://leitor-tabelas.streamlit.app (o primeiro acesso pode demorar, se o site estiver dormindo)

## Resultado no PDF do case

104 linhas em 5 páginas, uma delas escaneada. A planilha gerada está em `precos_extraidos.xlsx`.

| Situação | Linhas | O que é |
|---|---|---|
| OK | 95 | Passou em todas as regras |
| Ajustado | 3 | Errata, promoção com data e preço sem centavos |
| Conferir | 1 | Poltrona Juçara em couro, 14% abaixo do padrão |
| Atenção | 1 | Sofá Jatobá, 3 lugares, Grade 2: impresso 1.389,00, provável 13.890,00. Sai vazio até uma pessoa decidir |
| Sem preço no PDF | 4 | 2 sob consulta e 2 não oferecidos |

## Como rodar

1. Instale o Python 3.11 ou mais novo e o [Tesseract](https://tesseract-ocr.github.io/tessdoc/Installation.html), marcando o idioma português.
2. `pip install -r requirements.txt`
3. Só a planilha: `python leitor_de_precos.py Case_IA_Tabela_de_Precos_Exemplo.pdf`
4. O site: `streamlit run site_precos.py`

Testes: `python -m pytest -q`.

## Tabelas em outros formatos

Cada fornecedor monta a tabela do seu jeito. O leitor tenta, nesta ordem:

1. **O código entende os títulos.** Reconhece "Ref.", "Descrição", "Valor unitário" e outros, e trata como preço toda coluna com preços embaixo ("Veludo", "Grade 2").
2. **A IA sugere, uma pessoa confirma.** Título desconhecido aparece no site para confirmar. Nada vale antes disso. O formato fica salvo para aquele fornecedor.
3. **A IA transcreve a página** quando não há tabela. Preço que não está escrito na página é descartado, e tudo vai para conferência.

Em todos os casos, o programa conta os preços impressos e avisa se algum ficou de fora. Em `testes/formatos` há quatro tabelas fictícias para experimentar.

## Validação por IA (opcional)

Copie `.streamlit/secrets.toml.exemplo` para `.streamlit/secrets.toml` e coloque a chave. O comando é o mesmo: com chave, o programa usa a IA; sem chave, segue só com as regras. Para não usar mesmo tendo chave, acrescente `--sem-ia`.

São poucas chamadas por arquivo. A resposta fica em `cache_ia.json`, e o mesmo arquivo não é enviado de novo. A IA procura condições escritas que o código não trata e relê os preços duvidosos. Página escaneada é lida quatro vezes, com tratamentos de imagem diferentes: se as quatro batem e nenhuma regra estranha, o preço passa sozinho. Se não batem, fica retido e a IA relê para desempatar. A IA nunca escolhe preço, e frase que não existe na tabela é descartada.

No Gemini, cada modelo tem o próprio limite gratuito. O programa começa pelo `IA_MODELO` e, se ele estiver no limite ou fora do ar, passa sozinho para os outros. A planilha registra qual respondeu.

Para trocar de IA, mude `IA_PROVEDOR`, `IA_MODELO` e `IA_URL`. O código não muda.

## Fluxo no n8n (opcional)

O n8n recebe a tabela, chama o leitor, pergunta sobre os preços suspeitos e entrega o link do site já com a tabela aberta. Precisa do Node.js 24 e de três janelas de terminal, nesta pasta:

1. `python api_precos.py`
2. `streamlit run site_precos.py`
3. `npx n8n`, depois abra http://localhost:5678, importe `fluxo_n8n.json` e publique

O formulário fica em http://localhost:5678/form/recebimento-de-tabela. O n8n e o site dividem a pasta `tabelas`, então a resposta dada em um aparece no outro. `tabelas/registro.csv` guarda o tempo e a quantidade de itens parados por tabela.

O leitor também compara cada tabela com a anterior do mesmo fornecedor, reconhecido pelo CNPJ ou pelo nome. Preço que mudou muito diferente dos outros vai para conferência.

### Receber direto do e-mail (opcional)

`fluxo_n8n_email.json` é um segundo fluxo. Ele acompanha o marcador **Tabelas** da caixa de e-mail, manda cada PDF anexado para o leitor e avisa quem confere, com o link do site. Não lê o resto da caixa e não marca nem apaga mensagens.

1. No Gmail, crie o marcador `Tabelas` e um filtro que coloque nele os e-mails dos fornecedores.
2. Na conta Google, ligue a verificação em duas etapas e crie uma senha de app.
3. No n8n, importe o arquivo e crie duas credenciais com o seu e-mail e a senha de app: IMAP (`imap.gmail.com`, porta 993, SSL ligado) e SMTP (`smtp.gmail.com`, porta 465, SSL ligado).
4. No bloco **Definir quem recebe o aviso**, troque o e-mail. Depois publique o fluxo.

As senhas ficam só no n8n, não neste arquivo.

## O que ainda falta

- A entrada por e-mail foi testada com uma caixa de teste, não com uma conta real do Gmail.
- Os outros formatos em `testes/formatos` são fictícios. Falta testar com tabelas reais de outros fornecedores.
- O site público não guarda as tabelas enviadas nem os formatos confirmados. Isso funciona rodando localmente, com a pasta `tabelas`.
- Ligar a planilha ao sistema da empresa.

## Ajustar os limites de aviso

No começo da seção 3 de `leitor_de_precos.py`:

| Nome | Hoje | O que faz |
|---|---|---|
| `DESVIO_CONFERE` | 0.01 (1%) | A partir daqui, o preço vai para Conferir |
| `DESVIO_ATENCAO` | 0.25 (25%) | A partir daqui, o preço fica retido |
| `DESVIO_HISTORICO` | 0.05 (5 pontos) | Distância aceita do reajuste geral do fornecedor |

## Arquivos

| Arquivo | O que é |
|---|---|
| `leitor_de_precos.py` | O programa inteiro: leitura, regras, IA e planilha |
| `site_precos.py` | A tela: enviar, conferir e baixar |
| `api_precos.py` | A porta de entrada do n8n, só neste computador |
| `fluxo_n8n.json` | O fluxo para importar no n8n |
| `fluxo_n8n_email.json` | O mesmo, começando pelo e-mail |
| `precos_extraidos.xlsx` | A planilha gerada a partir do PDF do case, sem ajuste manual |
| `cache_ia.json` | Respostas da IA já guardadas, para não perguntar de novo |
| `testes/` | Comparam a leitura com os 104 valores do PDF e testam regras, IA simulada e uso simultâneo |
