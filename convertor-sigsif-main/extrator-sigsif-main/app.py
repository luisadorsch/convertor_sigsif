# Copyright (c) 2026 Luísa Dorsch Ferreira
# Projeto: Extrator de dados do SIGSIF
# Finalidade: extração, organização e exportação de informações para Excel.
# Aplicação: https://habilitados-pais.streamlit.app/

# Bibliotecas padrão do Python.
import os
import re
import tempfile

# Bibliotecas externas.
# fitz (PyMuPDF) lê o PDF, pandas monta a tabela e streamlit cria a interface.
import fitz
import pandas as pd
import streamlit as st


# Limpa um texto: troca sequências de espaços e quebras de linha por um único
# espaço e remove os espaços do início e do fim.
def normalizar_texto(texto):
    return re.sub(r"\s+", " ", texto).strip()


# Verifica se o texto tem formato de número de S.I.F. (de 1 a 5 dígitos).
# Retorna True ou False.
def eh_sif(texto):
    return bool(re.fullmatch(r"\d{1,5}", texto.strip()))


# Verifica se o texto tem formato de data (dd/mm/aaaa).
# Confere apenas o formato, não se a data existe no calendário.
def eh_data(texto):
    return bool(re.fullmatch(r"\d{2}/\d{2}/\d{4}", texto.strip()))


# Encontra os números de S.I.F. de uma página do PDF.
def localizar_sifs(page):
    # Cada palavra vem com suas coordenadas na página (x = horizontal,
    # y = vertical) e com os números de bloco, linha e posição.
    palavras = page.get_text("words")
    sifs = []
    for w in palavras:
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Considera S.I.F. apenas os números que estão na faixa horizontal
        # da coluna de S.I.F. (x entre 220 e 260).
        if 220 <= x0 <= 260 and eh_sif(texto):
            sifs.append({"sif": texto.strip(), "y": y0})
    # Retorna os S.I.F. ordenados de cima para baixo.
    return sorted(sifs, key=lambda x: x["y"])


# Monta o nome do estabelecimento de um S.I.F.
# y_inicio e y_fim delimitam a faixa vertical que pertence àquele S.I.F.
def extrair_estabelecimento(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Seleciona as palavras da coluna do estabelecimento (x de 55 a 220).
        if 55 <= x0 < 220 and y_inicio - 1 <= y0 < y_fim - 1:
            partes.append(w)
    # Ordena na sequência de leitura (de cima para baixo, da esquerda para a
    # direita) e junta as palavras em um único texto.
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Monta o nome do município de um S.I.F.
def extrair_municipio(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Seleciona as palavras da coluna do município (x de 295 a 410).
        if 295 <= x0 < 410 and y_inicio - 1 <= y0 < y_fim - 1:
            partes.append(w)
    # Ordena na sequência de leitura e junta as palavras.
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Obtém a UF (estado) de um S.I.F.
def extrair_uf(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Seleciona as palavras da coluna da UF (x de 260 a 295).
        if 260 <= x0 < 295 and y_inicio - 1 <= y0 < y_fim - 1:
            partes.append(w)
    # Ordena na sequência de leitura e junta as palavras.
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Identifica os produtos de uma página, juntando em um só os nomes que
# ocupam mais de uma linha.
def localizar_produtos(page):
    palavras = page.get_text("words")
    linhas = {}
    # 1ª etapa: separa as palavras da coluna de produtos (x de 400 a 650),
    # ignorando o topo e o rodapé (y fora de 100 a 560), e as agrupa por linha.
    for w in palavras:
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        if 400 <= x0 < 650 and 100 <= y0 <= 560:
            chave = (bloco, linha)
            if chave not in linhas:
                linhas[chave] = {"bloco": bloco, "linha": linha, "y": y0, "palavras": []}
            linhas[chave]["palavras"].append(w)

    # 2ª etapa: ordena as linhas de cima para baixo e monta o texto de cada
    # uma, com as palavras da esquerda para a direita.
    linhas_ordenadas = sorted(linhas.values(), key=lambda x: x["y"])
    linhas_texto = []
    for item in linhas_ordenadas:
        palavras_linha = sorted(item["palavras"], key=lambda x: x[0])
        texto = normalizar_texto(" ".join(w[4] for w in palavras_linha))
        if texto:
            linhas_texto.append({
                "texto": texto, "y": item["y"],
                "bloco": item["bloco"], "linha": item["linha"]
            })

    # 3ª etapa: junta as linhas em produtos.
    produtos = []
    produto_atual = None
    bloco_atual = None
    for linha in linhas_texto:
        texto = linha["texto"]
        bloco = linha["bloco"]
        # Mudança de bloco no PDF: guarda o produto anterior e inicia um novo.
        if bloco != bloco_atual:
            if produto_atual is not None:
                produtos.append(produto_atual)
            produto_atual = {
                "produto": texto, "y": linha["y"],
                "data_validade": "", "data_suspensao": ""
            }
            bloco_atual = bloco
            continue
        # No mesmo bloco, uma linha que começa com "PRODUTOS" também inicia
        # um novo produto.
        if texto.upper().startswith("PRODUTOS"):
            if produto_atual is not None:
                produtos.append(produto_atual)
            produto_atual = {
                "produto": texto, "y": linha["y"],
                "data_validade": "", "data_suspensao": ""
            }
        # Caso contrário, a linha é continuação do produto atual.
        elif produto_atual is not None:
            produto_atual["produto"] = normalizar_texto(produto_atual["produto"] + " " + texto)

    # Guarda o último produto, que ainda não havia sido adicionado.
    if produto_atual is not None:
        produtos.append(produto_atual)
    return produtos


# Encontra as datas de validade e de suspensão de uma página.
def localizar_datas(page):
    validades, suspensoes = [], []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        # Ignora o que não é data e o que está no topo ou no rodapé.
        if not eh_data(texto) or y0 < 100 or y0 > 560:
            continue
        # O centro horizontal da palavra indica a qual coluna a data pertence.
        cx = (x0 + x1) / 2
        if 650 <= cx <= 720:
            validades.append({"data_validade": texto.strip(), "y": y0})
        elif 740 <= cx <= 800:
            suspensoes.append({"data_suspensao": texto.strip(), "y": y0})
    # Retorna as duas listas ordenadas de cima para baixo.
    return {
        "validades": sorted(validades, key=lambda x: x["y"]),
        "suspensoes": sorted(suspensoes, key=lambda x: x["y"])
    }


# Extrai o texto de um produto dentro da faixa vertical informada
# (do início deste produto até o início do próximo).
def extrair_texto_produto(page, y_inicio, y_fim):
    partes = []
    for w in page.get_text("words"):
        x0, y0, x1, y1, texto, bloco, linha, palavra = w
        if 400 <= x0 < 650 and y_inicio - 1 <= y0 < y_fim:
            partes.append(w)
    partes.sort(key=lambda x: (x[1], x[0]))
    return normalizar_texto(" ".join(w[4] for w in partes))


# Reúne todas as informações de uma página e devolve uma lista de registros,
# um para cada combinação de S.I.F. e produto.
def processar_pagina(page, numero_pagina):
    sifs = localizar_sifs(page)
    produtos = localizar_produtos(page)
    datas = localizar_datas(page)
    validades, suspensoes = datas["validades"], datas["suspensoes"]

    # Associa a cada produto as datas que estão praticamente na mesma altura
    # (diferença de até 5 pontos). Havendo mais de uma, usa a mais próxima.
    for produto in produtos:
        candidatas = [d for d in validades if abs(d["y"] - produto["y"]) <= 5]
        if candidatas:
            produto["data_validade"] = min(candidatas, key=lambda d: abs(d["y"] - produto["y"]))["data_validade"]
        candidatas = [d for d in suspensoes if abs(d["y"] - produto["y"]) <= 5]
        if candidatas:
            produto["data_suspensao"] = min(candidatas, key=lambda d: abs(d["y"] - produto["y"]))["data_suspensao"]

    registros = []
    # Percorre cada S.I.F. A área dele vai até o próximo S.I.F. ou, no caso
    # do último, até o limite inferior da página (560).
    for i, registro_sif in enumerate(sifs):
        sif, y_sif = registro_sif["sif"], registro_sif["y"]
        y_proximo_sif = sifs[i + 1]["y"] if i + 1 < len(sifs) else 560
        estabelecimento = extrair_estabelecimento(page, y_sif, y_proximo_sif)
        municipio = extrair_municipio(page, y_sif, y_proximo_sif)
        uf = extrair_uf(page, y_sif, y_proximo_sif)

        # Seleciona os produtos que estão dentro da área deste S.I.F.
        produtos_sif = []
        for j, produto in enumerate(produtos):
            y_produto = produto["y"]
            if y_produto <= y_sif or y_produto >= y_proximo_sif:
                continue
            # O texto do produto termina onde começa o próximo produto
            # ou o próximo S.I.F., o que vier primeiro.
            y_proximo_produto = produtos[j + 1]["y"] if j + 1 < len(produtos) else y_proximo_sif
            y_fim = min(y_proximo_produto, y_proximo_sif)
            texto_produto = extrair_texto_produto(page, y_produto, y_fim)
            if texto_produto:
                produtos_sif.append({
                    "produto": texto_produto,
                    "dt_validade": produto["data_validade"],
                    "dt_suspensao": produto["data_suspensao"]
                })

        # Cria uma linha da futura planilha para cada produto, repetindo os
        # dados do estabelecimento.
        for produto in produtos_sif:
            registros.append({
                "Página": numero_pagina,
                "S.I.F.": sif,
                "Estabelecimento": estabelecimento,
                "UF": uf,
                "Município": municipio,
                "Produto": produto["produto"],
                "Dt. Validade": produto["dt_validade"],
                "Dt. Suspensão": produto["dt_suspensao"]
            })
    return registros


# Lê o PDF página por página, monta a tabela e gera o arquivo Excel.
# Retorna a tabela, o caminho do Excel e o nome do arquivo.
def gerar_excel(caminho_pdf, nome_base):
    todos_registros = []
    with fitz.open(caminho_pdf) as doc:
        total_paginas = len(doc)
        # Barra de progresso exibida na interface.
        progresso = st.progress(0, text="Processando PDF...")
        for i, page in enumerate(doc, start=1):
            todos_registros.extend(processar_pagina(page, i))
            progresso.progress(i / max(total_paginas, 1), text=f"Processando página {i} de {total_paginas}...")
        progresso.empty()

    # Define a ordem das colunas e cria a tabela (DataFrame).
    colunas = [
        "Página", "S.I.F.", "Estabelecimento", "UF", "Município",
        "Produto", "Dt. Validade", "Dt. Suspensão"
    ]
    df = pd.DataFrame(todos_registros, columns=colunas)
    # Salva o Excel na mesma pasta do PDF, em uma aba chamada "Dados".
    nome_base = re.sub(r'[\\/:*?"<>|]', "-", nome_base)

    nome_excel = nome_base + "_habilitados_produtos.xlsx"

    caminho_excel = os.path.join(
        os.path.dirname(caminho_pdf),
        nome_excel
    )
    with pd.ExcelWriter(caminho_excel, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Dados", index=False)
    return df, caminho_excel, nome_excel


# ==========================================
# INTERFACE DO APLICATIVO (STREAMLIT)
# ==========================================

# Configuração da página.
st.set_page_config(
    page_title="Conversor SIGSIF",
    page_icon="🔃",
    layout="centered"
)

st.title("🔃 Conversor SIGSIF")

st.caption(
    "Transforme relatórios PDF do SIGSIF em planilhas Excel."
)

st.markdown(
    "Anexe o relatório PDF baixado do SIGSIF. "
    "O sistema processará os registros e preparará uma planilha Excel para download."
)

# ------------------------------------------
# ANEXAR ARQUIVO PDF
# ------------------------------------------

arquivo_pdf = st.file_uploader(
    "Anexe o relatório PDF",
    type=["pdf"],
    help="Selecione o arquivo PDF baixado do SIGSIF."
)

# ------------------------------------------
# BOTÃO PARA CONVERTER
# ------------------------------------------

if st.button(
    "📊 Converter para Excel",
    type="primary",
    use_container_width=True,
    disabled=arquivo_pdf is None
):

    with st.status(
        "Iniciando processamento...",
        expanded=True
    ) as status:

        try:

            st.write("Preparando o arquivo PDF...")

            # Cria uma pasta temporária para armazenar os arquivos.
            with tempfile.TemporaryDirectory() as temp_dir:

                # Recupera o nome original do PDF, sem a extensão.
                nome_base = os.path.splitext(
                    arquivo_pdf.name
                )[0]

                # Define o caminho temporário do PDF.
                caminho_pdf = os.path.join(
                    temp_dir,
                    arquivo_pdf.name
                )

                # Salva o PDF anexado na pasta temporária.
                with open(caminho_pdf, "wb") as arquivo:
                    arquivo.write(arquivo_pdf.getvalue())

                st.write("PDF recebido com sucesso.")

                st.write("Transformando o PDF em uma planilha Excel...")

                # Processa o PDF e gera o Excel.
                df, caminho_excel, nome_excel = gerar_excel(
                    caminho_pdf,
                    nome_base
                )

                # Verifica se foram encontrados registros.
                if df.empty:

                    st.warning(
                        "O PDF foi processado, mas não foram encontrados registros. "
                        "Verifique se o arquivo corresponde ao formato esperado do SIGSIF."
                    )

                else:

                    st.success(
                        f"Conversão concluída: {len(df):,} registros encontrados."
                    )

                    # Exibe uma prévia das 30 primeiras linhas.
                    st.subheader("Prévia dos dados extraídos")

                    st.dataframe(
                        df.head(30),
                        use_container_width=True
                    )

                    # Lê o Excel para a memória antes que a pasta temporária
                    # seja apagada.
                    with open(caminho_excel, "rb") as f:
                        excel_bytes = f.read()

                    # Disponibiliza o Excel para download.
                    st.download_button(
                        "⬇️ Baixar Excel",
                        data=excel_bytes,
                        file_name=nome_excel,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

                status.update(
                    label="Processamento finalizado",
                    state="complete",
                    expanded=False
                )

        except Exception as e:

            status.update(
                label="Não foi possível concluir a conversão",
                state="error",
                expanded=True
            )

            st.error(str(e))

            st.info(
                "Verifique se o arquivo anexado é um PDF válido "
                "e se corresponde ao formato esperado do relatório SIGSIF."
            )

st.caption(
    "Ferramenta de apoio. Confira os dados extraídos antes de utilizá-los em documentos oficiais."
)
