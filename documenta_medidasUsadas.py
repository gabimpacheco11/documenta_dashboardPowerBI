"""
Documentador automático de dashboards Power BI -> Word
--------------------------------------------------------
Gera 1 arquivo .docx por .pbix, com:
  1. Nome do Relatório / Link para o Relatório
  2. Descrição (gerada automaticamente — revise antes de publicar)
  3. Fontes de Dados (nome, tipo, localização, proprietário, descrição)
  4. Medidas e Colunas Calculadas (com espaço pra Notas e Descrição)

Como usar (VSCode / local):
  1. pip install -r requirements.txt
  2. Ajuste PASTA_DASHBOARDS e PASTA_SAIDA logo abaixo
  3. python documentar_dashboards.py

IMPORTANTE: não descompacte os .pbix na mão. O script abre o zip sozinho.
"""

import re
import json
import zipfile
from pathlib import Path

import pandas as pd
from pbixray import PBIXRay
from docx import Document

# ============================================
# CONFIGURAÇÃO — ajuste os caminhos aqui
# ============================================
PASTA_DASHBOARDS = "C:/Users/gabim/OneDrive/Área de Trabalho/Gerador_relatorio_PowerBI/dashboards"
PASTA_SAIDA = "C:/Users/gabim/OneDrive/Área de Trabalho/Gerador_relatorio_PowerBI/dashboards/documentacao"

# Autoria do documento
AUTOR_DOCUMENTO = "Fabiana Moreira Pacheco"

# Se True, a tabela de Medidas e Colunas Calculadas mostra só o que está
# realmente em uso em algum gráfico/cartão/filtro do relatório.
# Se False, mostra todas as medidas/colunas do modelo (comportamento antigo).
SOMENTE_MEDIDAS_USADAS = True


# ============================================
# EXTRAÇÃO — Filtros Usados no Painel (slicers do canvas, via Report/Layout)
# ============================================
def _campo_do_select(item: dict) -> tuple:
    """Extrai (Tabela, Campo) de um item de 'Select' do prototypeQuery.
    Lida com Column/Measure/HierarchyLevel direto ou embrulhados em Aggregation."""
    if not isinstance(item, dict):
        return "", ""
    for chave in ("Column", "Measure", "HierarchyLevel"):
        if chave in item:
            tabela = item[chave].get("Expression", {}).get("SourceRef", {}).get("Entity", "")
            propriedade = item[chave].get("Property", "")
            return tabela or "-", propriedade or "-"
    if "Aggregation" in item:
        return _campo_do_select(item["Aggregation"].get("Expression", {}))
    return "", ""


def extrair_filtros_painel(caminho_arquivo: str) -> pd.DataFrame:
    """Lê o Report/Layout (dentro do .pbix, que é um zip) e lista os slicers
    (filtros visuais no canvas), dedupe por campo e mostra em quais páginas aparece.
    Não confundir com o painel de Filtros (visual/página/relatório) — isso aqui é
    a barra de slicers fixa que costuma ficar no topo do relatório."""
    colunas = ["Campo", "Tabela", "Tipo", "Páginas onde aparece"]
    try:
        with zipfile.ZipFile(caminho_arquivo, "r") as z:
            with z.open("Report/Layout") as f:
                conteudo = f.read().decode("utf-16-le", errors="ignore")
                layout = json.loads(conteudo)
    except (KeyError, zipfile.BadZipFile, json.JSONDecodeError) as e:
        print(f"  ⚠️  Não foi possível ler o layout do relatório (filtros do painel): {e}")
        return pd.DataFrame(columns=colunas)

    encontrados = {}  # (tabela, campo) -> set de páginas

    for secao in layout.get("sections", []):
        nome_pagina = secao.get("displayName", "Página sem nome")
        for vc in secao.get("visualContainers", []):
            try:
                config = json.loads(vc.get("config", "{}"))
            except (json.JSONDecodeError, TypeError):
                continue

            single_visual = config.get("singleVisual", {})
            if single_visual.get("visualType") != "slicer":
                continue

            selects = single_visual.get("prototypeQuery", {}).get("Select", [])
            for item in selects:
                tabela, campo = _campo_do_select(item)
                if not campo:
                    continue
                chave = (tabela, campo)
                encontrados.setdefault(chave, set()).add(nome_pagina)

    linhas = [
        {
            "Campo": campo,
            "Tabela": tabela,
            "Tipo": "Slicer (filtro visual)",
            "Páginas onde aparece": ", ".join(sorted(paginas)),
        }
        for (tabela, campo), paginas in encontrados.items()
    ]
    return pd.DataFrame(linhas, columns=colunas)


def _campos_de_filtros(filtros_json: str) -> set:
    """Nomes de campo (sem prefixo de tabela) referenciados num bloco de filtros
    do painel de Filtros (visual, página ou relatório)."""
    campos = set()
    try:
        filtros = json.loads(filtros_json or "[]")
    except (json.JSONDecodeError, TypeError):
        return campos
    for f in filtros:
        _, campo = _campo_do_select(f.get("expression", {}))
        if campo and campo != "-":
            campos.add(campo.strip().lower())
    return campos


def extrair_campos_usados_no_painel(caminho_arquivo: str) -> set:
    """Varre TODOS os visuais (gráficos, cartões, tabelas, slicers) e filtros
    (visual/página/relatório) e devolve o conjunto de nomes (minúsculo, sem
    prefixo de tabela) de tudo que está realmente em uso no relatório.

    Limitação importante: só enxerga o que está no canvas. Uma medida "auxiliar"
    que só é referenciada dentro da fórmula de OUTRA medida (ex: VAR x = [Medida Base])
    e nunca aparece sozinha em nenhum visual não é capturada aqui."""
    usados = set()
    try:
        with zipfile.ZipFile(caminho_arquivo, "r") as z:
            with z.open("Report/Layout") as f:
                conteudo = f.read().decode("utf-16-le", errors="ignore")
                layout = json.loads(conteudo)
    except (KeyError, zipfile.BadZipFile, json.JSONDecodeError) as e:
        print(f"  ⚠️  Não foi possível ler o layout do relatório (campos usados): {e}")
        return usados

    usados |= _campos_de_filtros(layout.get("filters", "[]"))

    for secao in layout.get("sections", []):
        usados |= _campos_de_filtros(secao.get("filters", "[]"))
        for vc in secao.get("visualContainers", []):
            usados |= _campos_de_filtros(vc.get("filters", "[]"))
            try:
                config = json.loads(vc.get("config", "{}"))
            except (json.JSONDecodeError, TypeError):
                continue
            selects = config.get("singleVisual", {}).get("prototypeQuery", {}).get("Select", [])
            for item in selects:
                _, campo = _campo_do_select(item)
                if campo and campo != "-":
                    usados.add(campo.strip().lower())

    return usados


def filtrar_medidas_usadas(df_medidas_colunas: pd.DataFrame, campos_usados: set) -> pd.DataFrame:
    """Mantém só as linhas de medida/coluna calculada cujo nome apareceu em
    algum visual ou filtro do relatório."""
    if df_medidas_colunas.empty:
        return df_medidas_colunas
    mascara = df_medidas_colunas["Nome"].astype(str).str.strip().str.lower().isin(campos_usados)
    return df_medidas_colunas[mascara].reset_index(drop=True)



# EXTRAÇÃO — Medidas e Colunas Calculadas (via pbixray)
# ============================================
def extrair_medidas_e_colunas(caminho_arquivo: str) -> pd.DataFrame:
    """Junta medidas DAX + colunas calculadas numa tabela só, já com
    colunas em branco pra Notas e Descrição (preenchimento manual)."""
    modelo = PBIXRay(caminho_arquivo)

    medidas = modelo.dax_measures.copy()
    if not medidas.empty:
        medidas = medidas.rename(columns={"Name": "Nome"})
        medidas["Tipo"] = "Medida"
        medidas = medidas[["Nome", "TableName", "Tipo", "Expression"]]

    colunas = modelo.dax_columns.copy()
    if not colunas.empty:
        colunas = colunas.rename(columns={"ColumnName": "Nome"})
        colunas["Tipo"] = "Coluna Calculada"
        colunas = colunas[["Nome", "TableName", "Tipo", "Expression"]]

    combinado = pd.concat([medidas, colunas], ignore_index=True) if not medidas.empty or not colunas.empty else pd.DataFrame(
        columns=["Nome", "TableName", "Tipo", "Expression"]
    )
    combinado = combinado.rename(columns={"TableName": "Tabela", "Expression": "Fórmula"})
    combinado["Notas"] = ""
    combinado["Descrição"] = ""
    return combinado


# ============================================
# EXTRAÇÃO — Fontes de Dados (via Power Query / M, dentro do pbixray)
# ============================================
_PADROES_FONTE = [
    (
        r"Table\.FromRows\(\s*Json\.Document\(\s*Binary\.Decompress",
        "Tabela Manual / Field Parameter",
        lambda m: "Dados embutidos no próprio .pbix (sem arquivo externo) — provável Field Parameter, confirme em Transformar Dados",
    ),
    (
        r"(?:Table\.FromRows\(|#table\s*\()",
        "Tabela Manual (Enter Data)",
        lambda m: "Dados inseridos manualmente dentro do Power BI (sem arquivo externo)",
    ),
    (r'Sql\.Database\(\s*"([^"]+)"\s*,\s*"([^"]+)"', "SQL Server", lambda m: f"{m.group(1)} / {m.group(2)}"),
    (r'PostgreSQL\.Database\(\s*"([^"]+)"\s*,\s*"([^"]+)"', "PostgreSQL", lambda m: f"{m.group(1)} / {m.group(2)}"),
    (r'MySQL\.Database\(\s*"([^"]+)"\s*,\s*"([^"]+)"', "MySQL", lambda m: f"{m.group(1)} / {m.group(2)}"),
    (r'AnalysisServices\.Database\(\s*"([^"]+)"\s*,\s*"([^"]+)"', "Analysis Services", lambda m: f"{m.group(1)} / {m.group(2)}"),
    (r'Excel\.Workbook\(\s*File\.Contents\(\s*"([^"]+)"', "Excel", lambda m: m.group(1)),
    (r'Csv\.Document\(\s*File\.Contents\(\s*"([^"]+)"', "CSV", lambda m: m.group(1)),
    (r'Web\.Contents\(\s*"([^"]+)"', "Web / API", lambda m: m.group(1)),
    (r'SharePoint\.(?:Files|Contents)\(\s*"([^"]+)"', "SharePoint", lambda m: m.group(1)),
    (r'Folder\.Files\(\s*"([^"]+)"', "Pasta Local/Rede", lambda m: m.group(1)),
    (r'OData\.Feed\(\s*"([^"]+)"', "OData Feed", lambda m: m.group(1)),
    (r'AzureStorage\.\w+\(\s*"([^"]+)"', "Azure Storage", lambda m: m.group(1)),
]


def _identificar_fonte(expressao: str) -> tuple:
    """Tenta reconhecer o tipo de fonte e a localização a partir do código M.
    Se não reconhecer o padrão, devolve um trecho da fórmula como pista."""
    if not expressao:
        return "Não identificado", "-"
    for padrao, tipo, extrator in _PADROES_FONTE:
        m = re.search(padrao, expressao)
        if m:
            return tipo, extrator(m)
    trecho = expressao.strip().replace("\n", " ")[:100]
    return "Não identificado (ver fórmula M)", trecho + ("..." if len(expressao) > 100 else "")


def extrair_fontes_dados(caminho_arquivo: str) -> pd.DataFrame:
    """Cada linha = uma tabela e a fonte de dados identificada na query M dela.
    Proprietário e Descrição ficam em branco — isso o arquivo não guarda."""
    modelo = PBIXRay(caminho_arquivo)
    power_query = modelo.power_query.copy()

    linhas = []
    for _, row in power_query.iterrows():
        tipo, localizacao = _identificar_fonte(row.get("Expression", ""))
        linhas.append({
            "Nome da Fonte": row.get("TableName", "-"),
            "Tipo": tipo,
            "Localização do Arquivo": localizacao,
            "Proprietário": "",
            "Descrição": "",
        })

    return pd.DataFrame(linhas, columns=["Nome da Fonte", "Tipo", "Localização do Arquivo", "Proprietário", "Descrição"])


# ============================================
# DESCRIÇÃO AUTOMÁTICA
# ============================================
def gerar_descricao_dashboard(nome_dashboard: str, n_tabelas: int, n_medidas: int, n_fontes: int) -> str:
    return (
        f'O relatório "{nome_dashboard}" utiliza {n_fontes} fonte(s) de dados, '
        f"organizadas em {n_tabelas} tabela(s) no modelo, com {n_medidas} medida(s)/coluna(s) calculada(s). "
        "Esta descrição foi gerada automaticamente a partir da estrutura do arquivo — "
        "revise e complemente com o objetivo de negócio real do relatório antes de publicar."
    )


# ============================================
# GERAÇÃO DO WORD
# ============================================
def _adicionar_tabela(doc: Document, cabecalhos: list, linhas: list, vazio_msg: str):
    if not linhas:
        p = doc.add_paragraph(vazio_msg)
        p.runs[0].italic = True
        return

    tabela = doc.add_table(rows=1, cols=len(cabecalhos))
    tabela.style = "Light Grid Accent 1"
    hdr_cells = tabela.rows[0].cells
    for i, cabecalho in enumerate(cabecalhos):
        hdr_cells[i].text = cabecalho
        hdr_cells[i].paragraphs[0].runs[0].bold = True

    for linha in linhas:
        row_cells = tabela.add_row().cells
        for i, valor in enumerate(linha):
            row_cells[i].text = str(valor) if valor not in (None, "") else "-"


def _separar_logica_e_html(expressao: str) -> dict:
    """Detecta o padrão comum de cards visuais: VARs de cálculo + RETURN com HTML
    embutido (<div>, <span>...). Separa 'lógica de negócio' de 'estilização visual'
    pra não misturar as duas coisas na hora de documentar."""
    if not expressao:
        return {"logica": "", "visual": None}

    match = re.search(r"\bRETURN\b", expressao, flags=re.IGNORECASE)
    if not match:
        return {"logica": expressao, "visual": None}

    logica = expressao[: match.start()].strip()
    retorno = expressao[match.end():].strip()
    contem_html = bool(re.search(r"<\s*(div|span|br|p|table|tr|td)\b", retorno, flags=re.IGNORECASE))

    if contem_html:
        return {"logica": logica or "(sem VARs — só o RETURN)", "visual": retorno}
    return {"logica": expressao, "visual": None}


def _adicionar_tabela_medidas(doc: Document, df_medidas_colunas: pd.DataFrame, vazio_msg: str):
    cabecalhos = ["Nome", "Tabela", "Tipo", "Fórmula DAX", "Notas", "Descrição"]

    if df_medidas_colunas.empty:
        p = doc.add_paragraph(vazio_msg)
        p.runs[0].italic = True
        return

    tabela = doc.add_table(rows=1, cols=len(cabecalhos))
    tabela.style = "Light Grid Accent 1"
    hdr_cells = tabela.rows[0].cells
    for i, cabecalho in enumerate(cabecalhos):
        hdr_cells[i].text = cabecalho
        hdr_cells[i].paragraphs[0].runs[0].bold = True

    for _, row in df_medidas_colunas.iterrows():
        cells = tabela.add_row().cells
        cells[0].text = str(row["Nome"])
        cells[1].text = str(row["Tabela"])
        cells[2].text = str(row["Tipo"])
        cells[4].text = "[PREENCHER]"
        cells[5].text = "[PREENCHER]"

        # Célula da Fórmula DAX — separada em Lógica x Formatação Visual quando aplicável
        partes = _separar_logica_e_html(str(row["Fórmula"]))
        cel_formula = cells[3]
        cel_formula.text = ""  # limpa o parágrafo padrão pra montar do zero
        p0 = cel_formula.paragraphs[0]

        if partes["visual"] is not None:
            p0.add_run("Lógica (regra de negócio):").bold = True
            cel_formula.add_paragraph(partes["logica"])

            p_label_html = cel_formula.add_paragraph()
            r2 = p_label_html.add_run("Formatação Visual (HTML — não afeta o cálculo):")
            r2.bold = True
            r2.italic = True

            cel_formula.add_paragraph(partes["visual"])
        else:
            p0.add_run(partes["logica"])


def gerar_documento_dashboard(
    nome_dashboard: str, df_medidas_colunas: pd.DataFrame, df_fontes: pd.DataFrame,
    df_filtros: pd.DataFrame, n_medidas_total: int = None,
) -> Document:
    doc = Document()

    # Metadados do arquivo (aparece em Propriedades > Autor no Word)
    doc.core_properties.author = AUTOR_DOCUMENTO

    # --- Espaço reservado para o logo oficial da Bayer ---
    # O logo (Cruz Bayer) é marca registrada — não é reproduzido automaticamente.
    # Baixe o arquivo oficial em identitynet.bayer.com e insira aqui manualmente
    # (Inserir > Imagens, no Word).
    p_logo = doc.add_paragraph()
    p_logo.add_run("[ESPAÇO RESERVADO PARA O LOGO OFICIAL DA BAYER — inserir manualmente via Identity Net]").italic = True

    # --- 1. Nome do Relatório / Link ---
    doc.add_heading(nome_dashboard, level=0)

    p_link = doc.add_paragraph()
    p_link.add_run("Link para o Relatório: ").bold = True
    p_link.add_run("[PREENCHER — link do Power BI Service]").italic = True

    p_autor = doc.add_paragraph()
    p_autor.add_run("Autor(a): ").bold = True
    p_autor.add_run(AUTOR_DOCUMENTO)

    # --- 2. Descrição ---
    doc.add_heading("Descrição", level=1)
    descricao = gerar_descricao_dashboard(
        nome_dashboard,
        n_tabelas=df_fontes["Nome da Fonte"].nunique() if not df_fontes.empty else 0,
        n_medidas=len(df_medidas_colunas),
        n_fontes=len(df_fontes),
    )
    doc.add_paragraph(descricao).runs[0].italic = True

    resumo = doc.add_paragraph()
    resumo.add_run("Resumo rápido:").bold = True
    texto_medidas = f"{len(df_medidas_colunas)} medida(s)/coluna(s) calculada(s) no modelo"
    if n_medidas_total is not None and n_medidas_total != len(df_medidas_colunas):
        texto_medidas = (
            f"{len(df_medidas_colunas)} medida(s)/coluna(s) calculada(s) em uso no painel "
            f"(de {n_medidas_total} no modelo total)"
        )
    for item in [
        f"{len(df_fontes)} fonte(s) de dados identificada(s)",
        texto_medidas,
        f"{len(df_filtros)} filtro(s)/slicer(s) identificado(s) no painel",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    # --- 3. Filtros Usados no Painel ---
    doc.add_heading("Filtros Usados no Painel", level=1)
    nota_filtros = doc.add_paragraph()
    nota_filtros.add_run(
        "Slicers (filtros visuais) encontrados no canvas do relatório. Quando o mesmo "
        "campo aparece em mais de uma página, é sinal de slicer sincronizado. O valor "
        "atualmente selecionado (ex: \"Todos\") não fica salvo no arquivo — só o campo "
        "usado como filtro."
    ).italic = True

    _adicionar_tabela(
        doc,
        ["Campo", "Tabela", "Tipo", "Páginas onde aparece"],
        [
            [row["Campo"], row["Tabela"], row["Tipo"], row["Páginas onde aparece"]]
            for _, row in df_filtros.iterrows()
        ],
        "Nenhum slicer identificado no relatório.",
    )

    # --- 4. Fontes de Dados ---
    doc.add_heading("Fontes de Dados", level=1)
    nota_fontes = doc.add_paragraph()
    nota_fontes.add_run(
        "Cada linha representa uma tabela do modelo e a fonte de dados identificada "
        "automaticamente a partir da query M (Power Query). Campos como Proprietário e "
        "Descrição não existem no arquivo .pbix — preencha manualmente."
    ).italic = True

    _adicionar_tabela(
        doc,
        ["Nome da Fonte", "Tipo", "Localização do Arquivo", "Proprietário", "Descrição"],
        [
            [row["Nome da Fonte"], row["Tipo"], row["Localização do Arquivo"], "[PREENCHER]", "[PREENCHER]"]
            for _, row in df_fontes.iterrows()
        ],
        "Nenhuma fonte de dados identificada (modelo pode ser somente DAX/calculado).",
    )

    # --- 5. Medidas e Colunas Calculadas ---
    doc.add_heading("Medidas e Colunas Calculadas", level=1)
    nota_medidas = doc.add_paragraph()
    texto_nota = (
        "Notas e Descrição precisam ser preenchidas manualmente — o Power BI não "
        "armazena a regra de negócio por trás da fórmula, só a fórmula em si."
    )
    if n_medidas_total is not None and n_medidas_total != len(df_medidas_colunas):
        texto_nota += (
            " Esta lista já está filtrada: mostra só o que está em uso em algum "
            "gráfico, cartão ou filtro do relatório (medidas usadas apenas dentro "
            "da fórmula de outra medida podem não aparecer aqui)."
        )
    nota_medidas.add_run(texto_nota).italic = True

    _adicionar_tabela_medidas(
        doc,
        df_medidas_colunas,
        "Nenhuma medida ou coluna calculada encontrada neste modelo.",
    )

    return doc


# ============================================
# ORQUESTRAÇÃO — 1 arquivo Word por dashboard
# ============================================
def processar_pasta(pasta: str, pasta_saida: str) -> list:
    pasta_path = Path(pasta)
    arquivos_pbix = list(pasta_path.glob("*.pbix"))

    Path(pasta_saida).mkdir(parents=True, exist_ok=True)
    arquivos_gerados = []

    if not arquivos_pbix:
        print(f"⚠️  Nenhum arquivo .pbix encontrado em: {pasta}")
        return arquivos_gerados

    for arquivo in arquivos_pbix:
        nome_dashboard = arquivo.stem
        print(f"Processando: {nome_dashboard}...")

        try:
            df_medidas_colunas = extrair_medidas_e_colunas(str(arquivo))
            df_fontes = extrair_fontes_dados(str(arquivo))
            df_filtros = extrair_filtros_painel(str(arquivo))

            n_medidas_total = len(df_medidas_colunas)
            if SOMENTE_MEDIDAS_USADAS:
                campos_usados = extrair_campos_usados_no_painel(str(arquivo))
                df_medidas_colunas = filtrar_medidas_usadas(df_medidas_colunas, campos_usados)

            doc = gerar_documento_dashboard(
                nome_dashboard, df_medidas_colunas, df_fontes, df_filtros, n_medidas_total
            )
        except Exception as e:
            print(f"  ❌ Erro ao processar {nome_dashboard}: {e}")
            doc = Document()
            doc.add_heading(nome_dashboard, level=0)
            doc.add_paragraph(f"Erro ao processar este dashboard: {e}").runs[0].italic = True

        caminho_saida = str(Path(pasta_saida) / f"{nome_dashboard}.docx")
        doc.save(caminho_saida)
        arquivos_gerados.append(caminho_saida)
        print(f"  ✅ Gerado: {caminho_saida}")

    return arquivos_gerados


if __name__ == "__main__":
    print(f"Buscando arquivos .pbix em: {PASTA_DASHBOARDS}\n")
    arquivos = processar_pasta(PASTA_DASHBOARDS, PASTA_SAIDA)

    if arquivos:
        print(f"\n✅ {len(arquivos)} documento(s) gerado(s) em: {PASTA_SAIDA}")