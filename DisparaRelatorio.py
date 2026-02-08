import requests
from bs4 import BeautifulSoup
import os
from datetime import datetime, timedelta
import pandas as pd
import openpyxl
import win32com.client as win32
from plotnine import (
    ggplot, aes, geom_line, geom_point, geom_label, geom_hline, labs,
    scale_x_date, scale_y_continuous, expand_limits, theme, element_text,
    scale_color_manual, scale_color_identity
    )

from bcb import sgs
import plotly.graph_objects as go
import re

# URL da página onde o link do CDI é publicado
pagina_url = "https://idex.jgp.com.br/idex-cdi-geral/"
pagina_url_infra = "https://idex.jgp.com.br/idex-infra/"

# 'paulo.vasconcelos@afinvest.com.br'
#emails = ['emanuelgandra00@gmail.com']
emails = ['researchrf@afinvest.com.br']
# Z:\Asset Management\Equipe\Emanuel\02-RelatorioCDI(JGP)

# Pasta onde o arquivo será salvo
# Antiga: "Z:/Asset Management/Equipe/Emanuel/0.5-RelatorioCDI(JGP)/dados"
# Novo Atalho:
output_dir = r"Z:\Asset Management\Equipe\Emanuel\02-RelatorioCDI(JGP)\dados"

# ---------------------------------------------------------------------
# Lista de emissores a excluir (aplicada em CDI e INFRA)
# ---------------------------------------------------------------------
EMISSORES_EXCLUIR = [
    "light",
    "aeris",
    "viveo",
    "americanas sa",
    "braskem",
    "ambipar",
    "casas bahia",
    "brk ambiental - participacoes s/a",
    "CM HOSPITALAR S.A.",
]

def filtrar_emissores(
    df: pd.DataFrame,
    coluna: str = "Emissor",
    emissores_excluir=None
) -> pd.DataFrame:
    """
    Remove do DataFrame as linhas cujos emissores estejam na lista
    'emissores_excluir'. A comparação é case-insensitive e usa contains.
    """
    if emissores_excluir is None:
        emissores_excluir = EMISSORES_EXCLUIR

    if coluna not in df.columns:
        print(
            f"Atenção: coluna '{coluna}' não encontrada em df. "
            f"Filtro de emissores NÃO foi aplicado."
        )
        return df

    df = df.copy()
    serie = df[coluna].astype(str).str.lower()

    padrao = "|".join(re.escape(e.lower()) for e in emissores_excluir)
    mask_excluir = serie.str.contains(padrao, na=False)

    df_filtrado = df[~mask_excluir]
    return df_filtrado


def buscar_link_download(url_pagina):
    # Faz o request da página
    response = requests.get(url_pagina)

    if response.status_code != 200:
        print(f"Erro ao acessar a página. Código: {response.status_code}")
        return None

    # Parse do conteúdo HTML
    soup = BeautifulSoup(response.content, 'html.parser')

    # Localiza o link de download do arquivo .xlsx
    link_element = soup.find('a', href=True, string="Base de dados")

    # Se não encontrar com o texto, busca pelo arquivo .xlsx
    if not link_element:
        link_element = soup.find('a', href=lambda href: href and href.endswith('.xlsx'))

    # Retorna o link completo, se encontrado
    if link_element:
        return link_element['href']

    print("Link de download não encontrado.")
    return None


def baixar_arquivo(url_download, pasta_destino):
    # Obtém a data de hoje no formato YYYY-MM-DD
    data_hoje = datetime.now().strftime("%Y-%m-%d")

    # Define o nome do arquivo com a data
    nome_arquivo = f"VARIACAO_CDI_{data_hoje}.xlsx"
    caminho_arquivo = os.path.join(pasta_destino, nome_arquivo)

    response = requests.get(url_download)
    if response.status_code == 200:
        with open(caminho_arquivo, "wb") as file:
            file.write(response.content)
        print(f"Download concluído com sucesso: {caminho_arquivo}")
        return caminho_arquivo
    else:
        print(f"Falha no download. Código: {response.status_code}")
        return None


def baixar_arquivo2(url_download, pasta_destino):
    """
    Faz download do arquivo, salvando com nome:
       VARIACAO_INFRA_YYYY-MM-DD.xlsx
    e retorna o caminho_arquivo
    """
    data_hoje = datetime.now().strftime("%Y-%m-%d")
    nome_arquivo = f"VARIACAO_INFRA_{data_hoje}.xlsx"
    caminho_arquivo = os.path.join(pasta_destino, nome_arquivo)

    response = requests.get(url_download)
    if response.status_code == 200:
        with open(caminho_arquivo, "wb") as file:
            file.write(response.content)
        print(f"Download concluído com sucesso: {caminho_arquivo}")
        return caminho_arquivo
    else:
        print(f"Falha no download. Código: {response.status_code}")
        return None


def AnalyseData(path_cdi, path_infra):
    """
    Lê o arquivo de CDI (path_cdi) e gera:
      - df_final (Top/Bottom 10 var. diária, apenas debêntures presentes nos 2 dias)
      - df_final_semana (Top/Bottom 10 var. semanal)
      - df_entradas (debêntures que entraram hoje no índice)
      - df_saidas   (debêntures que saíram hoje do índice)
      - textos de variação diária/semanal do índice
      - gráficos p, p2, p3, p4
    """
    # -----------------------------------------------------------
    # 1) Leitura e tratamento do arquivo CDI (path_cdi)
    # -----------------------------------------------------------

    df = pd.read_excel(path_cdi, sheet_name="Detalhado")
    df['Data'] = pd.to_datetime(df['Data'], errors='coerce')

    # Garante que as colunas principais são numéricas
    for col in ['Peso no índice (%)', 'Spread de compra (%)', 'Duration']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    colunas_dropar = [
        'MTM ponderado (%)', 'Variação ponderada (%)', 'Carrego ponderado (%)',
        'Segmento', 'Callable'
    ]
    df.drop(columns=colunas_dropar, inplace=True, errors='ignore')

    data_ultimas = df['Data'].dropna().sort_values(ascending=False).unique()[:2]
    data_ultima = data_ultimas[0]
    data_penultima = data_ultimas[1] if len(data_ultimas) > 1 else data_ultima

    df_hoje = df[df['Data'] == data_ultima].sort_values('Debênture').reset_index(drop=True)
    df_ontem = df[df['Data'] == data_penultima].sort_values('Debênture').reset_index(drop=True)

    # Peso*Spread para hoje e ontem (para var. diária do índice)
    df_hoje['variacao_hoje_diario'] = df_hoje['Peso no índice (%)'] * df_hoje['Spread de compra (%)']
    df_ontem['variacao_ontem_diario'] = df_ontem['Peso no índice (%)'] * df_ontem['Spread de compra (%)']
    var_dia = df_hoje['variacao_hoje_diario'].sum()
    var_ontem = df_ontem['variacao_ontem_diario'].sum()
    variacao_indice_diario = var_dia - var_ontem

    # -----------------------------------------------------------
    # 1.1) Merge com indicador para entradas / saídas
    # -----------------------------------------------------------
    df_variacao = pd.merge(
        df_hoje,
        df_ontem,
        on='Debênture',
        suffixes=('_hoje', '_ontem'),
        how='outer',
        indicator=True
    )

    # Calcula variação assumindo 0 para o dia inexistente
    df_variacao['Spread_hoje'] = df_variacao['Spread de compra (%)_hoje'].fillna(0.0)
    df_variacao['Spread_ontem'] = df_variacao['Spread de compra (%)_ontem'].fillna(0.0)
    df_variacao['Variação'] = df_variacao['Spread_hoje'] - df_variacao['Spread_ontem']

    # Status: presente nos 2 dias, só hoje (entrada), só ontem (saída)
    df_variacao['status'] = df_variacao['_merge'].map({
        'both': 'presente_nos_2',
        'left_only': 'so_hoje',    # entrou hoje
        'right_only': 'so_ontem'   # saiu hoje
    })

    # -----------------------------------------------------------
    # 1.2) Core (apenas debêntures presentes nos 2 dias) para Top/Bottom
    # -----------------------------------------------------------
    df_core = df_variacao[df_variacao['status'] == 'presente_nos_2'].copy()

    df_core['BID'] = df_core['Spread de compra (%)_hoje']
    df_core['Duration'] = df_core['Duration_hoje']

    df_core_sorted = df_core.sort_values(by=['Variação', 'Debênture'], ascending=[False, True])

    df_head = df_core_sorted.head(10).copy()
    df_tail = df_core_sorted.tail(10).copy().sort_values(by='Variação', ascending=True)

    df_head = df_head[['Debênture', 'BID', 'Duration', 'Variação']]
    df_tail = df_tail[['Debênture', 'BID', 'Duration', 'Variação']]

    df_head = df_head.rename(columns={'Variação': 'Top 10 Variações'})
    df_tail = df_tail.rename(columns={'Variação': 'Bottom 10 Variações'})

    # Formatação
    df_head['BID'] = df_head['BID'].apply(lambda x: f"{x * 100:.2f}%")
    df_tail['BID'] = df_tail['BID'].apply(lambda x: f"{x * 100:.2f}%")

    df_head['Top 10 Variações'] = df_head['Top 10 Variações'].apply(lambda x: f"{round(x * 10000, 2)} bps")
    df_tail['Bottom 10 Variações'] = df_tail['Bottom 10 Variações'].apply(lambda x: f"{round(x * 10000, 2)} bps")

    df_head['Duration'] = df_head['Duration'].fillna(0).apply(lambda x: f"{x:.2f}")
    df_tail['Duration'] = df_tail['Duration'].fillna(0).apply(lambda x: f"{x:.2f}")

    df_head = df_head.reset_index(drop=True)
    df_tail = df_tail.reset_index(drop=True)
    df_final = pd.concat([df_head, df_tail], axis=1)

    # -----------------------------------------------------------
    # 1.3) Entradas e saídas do índice
    # -----------------------------------------------------------
    df_entradas = df_variacao[df_variacao['status'] == 'so_hoje'].copy()
    df_saidas   = df_variacao[df_variacao['status'] == 'so_ontem'].copy()

    # Entradas: só existem hoje (usamos dados de _hoje)
    if not df_entradas.empty:
        df_entradas['BID'] = df_entradas['Spread de compra (%)_hoje']
        df_entradas['Duration'] = df_entradas['Duration_hoje']
        df_entradas = df_entradas[['Debênture', 'BID', 'Duration']].copy()

        df_entradas['BID'] = df_entradas['BID'].apply(lambda x: f"{x * 100:.2f}%")
        df_entradas['Duration'] = df_entradas['Duration'].fillna(0).apply(lambda x: f"{x:.2f}")

    else:
        df_entradas = pd.DataFrame(columns=['Debênture', 'BID', 'Duration'])

    # Saídas: só existiam ontem (usamos dados de _ontem)
    if not df_saidas.empty:
        df_saidas['BID'] = df_saidas['Spread de compra (%)_ontem']
        df_saidas['Duration'] = df_saidas['Duration_ontem']
        df_saidas = df_saidas[['Debênture', 'BID', 'Duration']].copy()

        df_saidas['BID'] = df_saidas['BID'].apply(lambda x: f"{x * 100:.2f}%")
        df_saidas['Duration'] = df_saidas['Duration'].fillna(0).apply(lambda x: f"{x:.2f}")

    else:
        df_saidas = pd.DataFrame(columns=['Debênture', 'BID', 'Duration'])

    # -----------------------------------------------------------
    # 2) Cálculo de variação semanal do CDI
    # -----------------------------------------------------------
    data_semana = data_ultima - timedelta(days=7)
    df_semana = df[(df['Data'] >= data_semana) & (df['Data'] <= data_ultima)]
    data_semana = df_semana['Data'].min()

    df_semana_hoje = df_semana[df_semana['Data'] == data_ultima]
    df_semana_primeiro = df_semana[df_semana['Data'] == data_semana]

    df_semana_hoje['variacao_hoje_diario'] = (
        df_semana_hoje['Peso no índice (%)'] * df_semana_hoje['Spread de compra (%)']
    )
    df_semana_primeiro['variacao_ontem_diario'] = (
        df_semana_primeiro['Peso no índice (%)'] * df_semana_primeiro['Spread de compra (%)']
    )

    var_hj = df_semana_hoje['variacao_hoje_diario'].sum()
    var_prim = df_semana_primeiro['variacao_ontem_diario'].sum()
    variacao_indice_semanal = var_hj - var_prim

    df_semana = df_semana.groupby('Debênture').agg(
        first=('Spread de compra (%)', 'first'),
        last=('Spread de compra (%)', 'last'),
        Duration=('Duration', 'first')
    )

    df_semana['Variação'] = df_semana['last'] - df_semana['first']
    df_semana_primeiros = df_semana.sort_values(by='Variação', ascending=False).head(10).reset_index()
    df_semana_ultimos = df_semana.sort_values(by='Variação', ascending=False).tail(10)
    df_semana_ultimos = df_semana_ultimos.sort_values(by='Variação', ascending=True).reset_index()

    df_semana_primeiros.rename(
        columns={'first': 'Spread Inicial', 'last': 'BID', 'Variação': 'Top 10 Variações'},
        inplace=True
    )
    df_semana_ultimos.rename(
        columns={'first': 'Spread Inicial', 'last': 'BID', 'Variação': 'Bottom 10 Variações'},
        inplace=True
    )

    df_semana_primeiros.drop(columns='Spread Inicial', inplace=True)
    df_semana_ultimos.drop(columns='Spread Inicial', inplace=True)

    df_semana_primeiros['Top 10 Variações'] = df_semana_primeiros['Top 10 Variações'].apply(
        lambda x: f"{round(x * 10000, 2)} bps"
    )
    df_semana_ultimos['Bottom 10 Variações'] = df_semana_ultimos['Bottom 10 Variações'].apply(
        lambda x: f"{round(x * 10000, 2)} bps"
    )

    df_semana_primeiros['BID'] = df_semana_primeiros['BID'].apply(lambda x: f"{x * 100:.2f}%")
    df_semana_ultimos['BID'] = df_semana_ultimos['BID'].apply(lambda x: f"{x * 100:.2f}%")

    df_semana_primeiros['Duration'] = df_semana_primeiros['Duration'].fillna(0).apply(lambda x: f"{x:.2f}")
    df_semana_ultimos['Duration'] = df_semana_ultimos['Duration'].fillna(0).apply(lambda x: f"{x:.2f}")

    df_final_semana = pd.concat([df_semana_primeiros, df_semana_ultimos], axis=1)

    variacao_indice_diario = f"{round(variacao_indice_diario * 10000, 2)} bps"
    variacao_indice_semanal = f"{round(variacao_indice_semanal * 10000, 2)} bps"

    # -----------------------------------------------------------
    # 3) Gráficos p e p2 do CDI
    # -----------------------------------------------------------
    # Montar df_time pra variação diária em bps
    df_time = df.groupby('Data').apply(
        lambda x: (x['Peso no índice (%)'] * x['Spread de compra (%)']).sum()
    ).reset_index()
    df_time.columns = ['Data', 'Spread Médio']

    variacao_diaria_bps = df_time.copy()
    variacao_diaria_bps['Spread Médio'] = df_time['Spread Médio'].diff().dropna() * 10000
    variacao_diaria_bps.dropna(inplace=True)
    variacao_diaria_bps.rename(columns={'Spread Médio': 'Spread_Medio'}, inplace=True)
    variacao_diaria_bps['Spread_Medio'] = pd.to_numeric(variacao_diaria_bps['Spread_Medio'], errors='coerce')
    variacao_diaria_bps['Data'] = pd.to_datetime(variacao_diaria_bps['Data'])

    # Filtro dos últimos ~8 dias pra não poluir
    variacao_diaria_bps = variacao_diaria_bps[variacao_diaria_bps['Data'] >= data_semana - timedelta(days=8)]
    variacao_diaria_bps['Spread_Label'] = variacao_diaria_bps['Spread_Medio'].apply(lambda x: f"{x:.2f} bps")

    y_min = int(min(0, variacao_diaria_bps['Spread_Medio'].min())) - 3
    y_max = int(variacao_diaria_bps['Spread_Medio'].max()) + 3

    variacao_diaria_bps['Data_Str'] = pd.Categorical(
        variacao_diaria_bps['Data'].dt.strftime('%d %b'),
        categories=variacao_diaria_bps['Data'].dt.strftime('%d %b'),
        ordered=True
    )

    p = (
        ggplot(variacao_diaria_bps, aes(x="Data_Str", y="Spread_Medio", group=1))
        + geom_line(color="#003366")
        + geom_point()
        + geom_label(aes(label="Spread_Label"), fill="lightgray", color="black", size=8)
        + geom_hline(yintercept=0, linetype="dashed", color="black")
        + labs(
            title="Variação Diária (em bps) do Idex JGP",
            x="Data",
            y="Variação diária (bps)"
        )
        + scale_y_continuous(breaks=range(y_min, y_max))
        + expand_limits(y=0)
        + theme(figure_size=(14, 8), axis_text_x=element_text(rotation=45),
                plot_title=element_text(color="#003366"))
    )

    # p2 (Spread Médio Ponderado do Índice JGP)
    df2 = df.copy()
    df2['Data'] = pd.to_datetime(df2['Data'])
    df2['Peso no índice (%)'] = df2['Peso no índice (%)'].astype(float) * 100
    df2['Spread de compra (%)'] = df2['Spread de compra (%)'].astype(float)

    # >>> Filtro por EMISSOR (CDI) usando função genérica <<<
    df2 = filtrar_emissores(df2, coluna="Emissor")

    df_time_cdi = df2.groupby('Data').apply(
        lambda x: (x['Peso no índice (%)'] * x['Spread de compra (%)']).sum()
    ).reset_index()
    df_time_cdi.columns = ['Data', 'Spread Médio']
    df_time_cdi = df_time_cdi.sort_values('Data')
    df_time_cdi2 = df_time_cdi[df_time_cdi['Data'] >= data_semana - timedelta(days=30)].copy()

    df_time_cdi2['Spread_Label'] = df_time_cdi2['Spread Médio'].apply(lambda x: f"{x:.2f}%")
    df_time_cdi2['Data_Str'] = pd.Categorical(
        df_time_cdi2['Data'].dt.strftime('%d %b'),
        categories=df_time_cdi2['Data'].dt.strftime('%d %b'),
        ordered=True
    )

    p2 = (
        ggplot(df_time_cdi2, aes(x="Data_Str", y="Spread Médio", group=1))
        + geom_line(color="#003366")
        + geom_point(color="#003366")
        + geom_label(aes(label="Spread_Label"), fill="lightgray", color="black", size=8)
        + labs(
            title="Spread Médio Ponderado do Índice JGP",
            x="Data",
            y="Spread Médio (%)"
        )

        + theme(
            figure_size=(14, 8),
            axis_text_x=element_text(rotation=45),
            plot_title=element_text(color="#003366")
        )
        
    )

    # -----------------------------------------------------------
    # 4) Ler INFRA (path_infra) e gerar spreads a plotar
    # -----------------------------------------------------------
    df_infra = pd.read_excel(path_infra, sheet_name="Detalhado")
    df_infra['Data'] = pd.to_datetime(df_infra['Data'], errors='coerce')

    # Filtro de emissores também para o INFRA
    df_infra = filtrar_emissores(df_infra, coluna="Emissor")

    # 4.1  coluna de spread isento em decimal
    if 'MID spread (Bps/NTNB)' in df_infra.columns:
        df_infra['Spread Isento'] = df_infra['MID spread (Bps/NTNB)'].astype(float) / 1e4
    else:
        df_infra['Spread Isento'] = df_infra['Spread de compra (%)'].astype(float)

    # 4.2  premissas e CDI
    aliq17_5 = 0.175
    aliq15 = 0.15

    IR_INFRA = 0.05  # 5 %
    data_ini = (df_infra['Data'].min() - pd.DateOffset(days=5)).strftime('%Y-%m-%d')
    data_fim = (df_infra['Data'].max() + pd.DateOffset(days=5)).strftime('%Y-%m-%d')

    df_cdi = (
        sgs.get(4389, start=data_ini, end=data_fim)
        .reset_index()
    )

    df_cdi.columns = ['Data', 'CDI_a_aa']
    df_cdi['CDI_a_aa'] = df_cdi['CDI_a_aa'].astype(float) / 100.0

    # 4.3  junta CDI à base INFRA e calcula spreads linha-a-linha
    df_infra = df_infra.merge(df_cdi, on='Data', how='left')
    df_infra['f_CDI'] = 1 + df_infra['CDI_a_aa']

    # ► NTNB bruto  (spread puro sobre CDI)
    df_infra['Spread_bruto'] = df_infra['Spread Isento']

    # ► NTNB líq 5 %  (IR sobre a taxa nominal completa)
    f_isento_nom = df_infra['f_CDI'] * (1 + df_infra['Spread Isento'])  # fator bruto
    yield_isento = f_isento_nom - 1
    yield_isento_l = yield_isento * (1 - IR_INFRA)                       # IR 5 %
    f_isento_l = 1 + yield_isento_l
    df_infra['Spread_liq_5'] = f_isento_l / df_infra['f_CDI'] - 1        # spread vs. CDI

    # 4.4  pondera pelos pesos para obter série diária
    df_infra_time = (
        df_infra.groupby('Data')
        .apply(lambda x: pd.Series({
            'NTNB_bruto': (x['Peso no índice (%)'] * x['Spread_bruto']).sum(),
            'NTNB_lq_5': (x['Peso no índice (%)'] * x['Spread_liq_5']).sum()
        }))
        .reset_index()
    )
    df_infra_time = (
        df_infra_time
        .sort_values('Data')
        .loc[lambda d: d['Data'] >= data_semana - timedelta(days=30)]
    )

    # 4.5  Spread CDI (já tínhamos)  + junta tudo
    df_time_cdi2['Spread CDI'] = df_time_cdi2['Spread Médio'] / 100.0
    df_merge_cdi = (
        df_time_cdi2[['Data', 'Spread CDI']]
        .merge(df_cdi[['Data', 'CDI_a_aa']], on='Data', how='left')
    )
    df_junto = (
        df_merge_cdi
        .merge(df_infra_time, on='Data', how='left')   # NTNB_bruto, NTNB_lq_5
    )

    incluir_aliquota_cheia = False

    # -----------------------------------------------------------
    # 4.6  ― Spreads do IDEX *sobre o CDI líquido* (aliq 17,5 % e 15 %)
    # -----------------------------------------------------------

    if incluir_aliquota_cheia:
        aliq = 0.175
        df_junto['Fator_CDI_Bruto'] = (1 + df_junto['CDI_a_aa']) * (1 + df_junto['Spread CDI']) - 1
        df_junto['CDI_Liq'] = df_junto['CDI_a_aa'] * (1 - aliq)
        df_junto['Fator_CDI_Tarifado'] = (1 + df_junto['Fator_CDI_Bruto']) * (1 - aliq) - 1
        df_junto['Spread_CDI_Tarifado'] = ((df_junto['Fator_CDI_Bruto']) * (1 - aliq) + 1) / (
            (df_junto['CDI_a_aa'] + 1)
        ) - 1
        df_junto['Spread_Idex_liq_17_5'] = df_junto['Spread_CDI_Tarifado']

    aliq2 = 0.15
    df_junto['Fator_CDI_Bruto2'] = (1 + df_junto['CDI_a_aa']) * (1 + df_junto['Spread CDI']) - 1
    df_junto['CDI_Liq2'] = df_junto['CDI_a_aa'] * (1 - aliq2)
    df_junto['Fator_CDI_Tarifado2'] = (1 + df_junto['Fator_CDI_Bruto2']) * (1 - aliq2) - 1
    df_junto['Spread_CDI_Tarifado2'] = ((df_junto['Fator_CDI_Bruto2']) * (1 - aliq2) + 1) / (
        (df_junto['CDI_a_aa'] + 1)
    ) - 1
    df_junto['Spread_Idex_liq_15'] = df_junto['Spread_CDI_Tarifado2']

    # -----------------------------------------------------------
    # 5)  prepara DF para plot (p3 e p4)
    # -----------------------------------------------------------

    df_plot = df_junto.copy()

    df_plot['Spread Idex Infra (Isento)'] = df_plot['NTNB_bruto'] * 100
    df_plot['Spread Idex CDI (15%)'] = df_plot['Spread_Idex_liq_15'] * 100

    if incluir_aliquota_cheia:
        df_plot['Spread Idex Infra (5%)'] = df_plot['NTNB_lq_5'] * 100
        df_plot['Spread Idex CDI (17,5%)'] = df_plot['Spread_Idex_liq_17_5'] * 100

    value_vars_grafico1 = [
        'Spread Idex Infra (Isento)',
        'Spread Idex CDI (15%)'
    ]
    if incluir_aliquota_cheia:
        value_vars_grafico1.extend([
            'Spread Idex Infra (5%)',
            'Spread Idex CDI (17,5%)'
        ])

    df_melt = (
        df_plot.melt(
            id_vars=['Data'],
            value_vars=value_vars_grafico1,
            var_name='Tipo', value_name='Spread')
        .dropna()
        .sort_values(['Data', 'Tipo'])
    )

    df_melt['Data_Str'] = pd.Categorical(
        df_melt['Data'].dt.strftime('%d %b'),
        ordered=True,
        categories=sorted(df_melt['Data'].dt.strftime('%d %b').unique())
    )

    df_melt['Label'] = df_melt['Spread'].apply(lambda x: f'{x:.2f}%')

    # -----------------------------------------------------------
    # 6) gráfico plotly p3
    # -----------------------------------------------------------
    dash_map = {'solid': None, 'dash': 'dash'}

    style = {
        'Spread Idex Infra (Isento)': ('#C00000', 'dash'),
        'Spread Idex Infra (5%)': ('#C00000', 'solid'),
        'Spread Idex CDI (17,5%)': ('#003366', 'solid'),
        'Spread Idex CDI (15%)': ('#003366', 'dash')
    }

    name_map = {
        'Spread Idex Infra (Isento)': 'Spread Idex Infra (Isento)',
        'Spread Idex Infra (5%)': 'Spread Idex Infra (5%)',
        'Spread Idex CDI (17,5%)': 'Spread Idex CDI (17,5%)',
        'Spread Idex CDI (15%)': 'Spread Idex CDI (15%)'
    }

    fig = go.Figure()

    for tipo, g_tipo in df_melt.groupby("Tipo"):
        cor, ln = style[tipo]
        fig.add_trace(
            go.Scatter(
                x=g_tipo["Data_Str"], y=g_tipo["Spread"],
                mode="lines+markers+text",
                name=name_map[tipo],
                line=dict(color=cor, width=2, dash=dash_map[ln]),
                marker=dict(size=6, color=cor),
                text=g_tipo["Label"], textposition="top center",
                hovertemplate="%{y:.2f}%<extra></extra>",
            )
        )

    fig.update_layout(
        plot_bgcolor="#ebebeb",
        title=dict(text="Spreads do Idex (CDI/INFRA) sobre CDI",
                   x=0.5, font=dict(size=20, color="#003366")),
        xaxis=dict(title="Data", tickangle=-45),
        yaxis=dict(title="Spread (%)", rangemode="tozero"),
        legend=dict(orientation="h", x=0, y=-0.25, xanchor="left"),
        width=1350,
        height=600,
        margin=dict(t=80, b=170, l=60, r=40),
        annotations=[
            dict(text="<i>Premissa: IPCA + B = CDI</i>",
                 showarrow=False,
                 xref="paper", yref="paper",
                 x=0.5, y=-0.40,
                 font=dict(size=12, color="grey"),
                 align="center")
        ],
    )

    p3 = fig  # gráfico final comparativo

    # --- Gráfico de Diferenças (p4) ---
    df_plot["∆ Dash"] = df_plot["Spread Idex Infra (Isento)"] - df_plot["Spread Idex CDI (15%)"]
    value_vars_grafico2 = ["∆ Dash"]

    if incluir_aliquota_cheia:
        df_plot["∆ Solid"] = df_plot["Spread Idex Infra (5%)"] - df_plot["Spread Idex CDI (17,5%)"]
        value_vars_grafico2.append("∆ Solid")

    df_melt4 = (
        df_plot.melt(
            id_vars=["Data"],
            value_vars=value_vars_grafico2,
            var_name="Tipo", value_name="Spread")
        .dropna()
        .sort_values(["Data", "Tipo"])
    )

    df_melt4["Data_Str"] = pd.Categorical(
        df_melt4["Data"].dt.strftime("%d %b"),
        ordered=True,
        categories=sorted(df_melt4["Data"].dt.strftime("%d %b").unique())
    )
    df_melt4["Label"] = df_melt4["Spread"].apply(lambda x: f"{x:.2f}%")

    dash_map4 = {"∆ Dash": "dash", "∆ Solid": None}
    color_map4 = {"∆ Dash": "#003366", "∆ Solid": "#C00000"}
    name_map4 = {
        "∆ Dash": "Δ (Infra Isento – CDI 15 %)",
        "∆ Solid": "Δ (Infra 5 % – CDI 17,5 %)"
    }

    fig4 = go.Figure()

    for tipo, g_tipo in df_melt4.groupby("Tipo"):
        fig4.add_trace(
            go.Scatter(
                x=g_tipo["Data_Str"], y=g_tipo["Spread"],
                mode="lines+markers+text",
                name=name_map4[tipo],
                line=dict(color=color_map4[tipo],
                          width=2,
                          dash=dash_map4[tipo]),
                marker=dict(size=6, color=color_map4[tipo]),
                text=g_tipo["Label"], textposition="top center",
                hovertemplate="%{y:.2f}%<extra></extra>",
            )
        )

    fig4.update_layout(
        plot_bgcolor="#ebebeb",
        title=dict(text="Diferença entre os spreads (Infra × CDI)",
                   x=0.5, font=dict(size=20, color="#003366")),
        xaxis=dict(title="Data", tickangle=-45),
        yaxis=dict(title="Δ Spread (%)", rangemode="tozero"),
        legend=dict(orientation="h", x=0, y=-0.25, xanchor="left"),
        width=1350, height=600,
        margin=dict(t=80, b=170, l=60, r=40),
        annotations=[dict(text="<i>Premissa: IPCA + B = CDI</i>",
                          showarrow=False,
                          xref="paper", yref="paper",
                          x=0.5, y=-0.40,
                          font=dict(size=12, color="grey"),
                          align="center")]
    )

    p4 = fig4   # novo gráfico de diferença

    # Retorno com novos DFs de entradas/saídas
    return (
        df_final,               # top/bottom 10 var. diária (apenas debêntures presentes nos 2 dias)
        df_final_semana,        # top/bottom 10 var. semanal
        df_entradas,            # debêntures que entraram hoje
        df_saidas,              # debêntures que saíram hoje
        variacao_indice_diario, # texto ex.: "2,45 bps"
        variacao_indice_semanal,# texto ex.: "5,31 bps"
        p,                      # gráfico var. diária
        p2,                     # gráfico spread médio
        p3,                     # gráfico comparativo (CDI × isento)
        p4
    )


def rename_duplicate_bid_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Renomeia colunas duplicadas que se chamam 'BID', 'Duration' ou 'Debênture'
    para 'BID_2', 'Duration_2', 'Debênture_2', etc.
    Retorna o próprio DataFrame com as colunas ajustadas.
    """
    bid_count = 0
    duration_count = 0
    debenture_count = 0

    new_cols = []

    for col in df.columns:
        if col == "BID":
            bid_count += 1
            if bid_count == 1:
                new_cols.append("BID")
            else:
                new_cols.append(f"BID_{bid_count}")

        elif col == 'Duration':
            duration_count += 1
            if duration_count == 1:
                new_cols.append('Duration')
            else:
                new_cols.append(f'Duration_{duration_count}')

        elif col == 'Debênture':
            debenture_count += 1
            if debenture_count == 1:
                new_cols.append('Debênture')
            else:
                new_cols.append(f'Debênture_{debenture_count}')

        else:
            new_cols.append(col)

    df.columns = new_cols
    return df


def enviar_email(
    df_final,
    df_final_semana,
    df_entradas,
    df_saidas,
    variacao_indice_diario,
    variacao_indice_semanal,
    emails,
    p,
    p2,
    p3,
    p4
):
    """
    Envia email com:
      - tabela diária (Top/Bottom 10)
      - tabela semanal (Top/Bottom 10)
      - (opcional) tabela de entradas no índice
      - (opcional) tabela de saídas do índice
      - gráficos embutidos
    """

    # 1) Renomear colunas duplicadas internamente
    df_final = rename_duplicate_bid_columns(df_final.copy())
    df_final_semana = rename_duplicate_bid_columns(df_final_semana.copy())

    if df_entradas is not None and not df_entradas.empty:
        df_entradas = rename_duplicate_bid_columns(df_entradas.copy())
    if df_saidas is not None and not df_saidas.empty:
        df_saidas = rename_duplicate_bid_columns(df_saidas.copy())

    # 2) Identificar colunas Debênture para estilização
    deb_cols_final = [col for col in df_final.columns if 'Debênture' in col]
    deb_cols_semana = [col for col in df_final_semana.columns if 'Debênture' in col]

    deb_cols_entradas = []
    deb_cols_saidas = []
    if df_entradas is not None and not df_entradas.empty:
        deb_cols_entradas = [col for col in df_entradas.columns if 'Debênture' in col]
    if df_saidas is not None and not df_saidas.empty:
        deb_cols_saidas = [col for col in df_saidas.columns if 'Debênture' in col]

    df_final.reset_index(drop=True, inplace=True)
    df_final_semana.reset_index(drop=True, inplace=True)
    if df_entradas is not None and not df_entradas.empty:
        df_entradas.reset_index(drop=True, inplace=True)
    if df_saidas is not None and not df_saidas.empty:
        df_saidas.reset_index(drop=True, inplace=True)

    # 3) Tabelas diária e semanal
    df_final_styled_html = df_final.style.apply(
        lambda x: ['font-weight: bold' if x.name in deb_cols_final else '' for _ in x],
        axis=0
    ).hide(axis="index").to_html(
        index=False,
        justify='center',
        classes='table table-striped table-bordered table-hover table-sm'
    )

    df_final_semana_styled_html = df_final_semana.style.apply(
        lambda x: ['font-weight: bold' if x.name in deb_cols_semana else '' for _ in x],
        axis=0
    ).hide(axis="index").to_html(
        index=False,
        justify='center',
        classes='table table-striped table-bordered table-hover table-sm'
    )

    df_final_styled_html = df_final_styled_html.replace('<th></th>', '')
    df_final_semana_styled_html = df_final_semana_styled_html.replace('<th></th>', '')

    df_final_styled_html = re.sub(r'BID_\d+', 'BID', df_final_styled_html)
    df_final_styled_html = re.sub(r'Duration_\d+', 'Duration', df_final_styled_html)
    df_final_styled_html = re.sub(r'Debênture_\d+', 'Debênture', df_final_styled_html)

    df_final_semana_styled_html = re.sub(r'BID_\d+', 'BID', df_final_semana_styled_html)
    df_final_semana_styled_html = re.sub(r'Duration_\d+', 'Duration', df_final_semana_styled_html)
    df_final_semana_styled_html = re.sub(r'Debênture_\d+', 'Debênture', df_final_semana_styled_html)

    # 4) HTML de Entradas (opcional)
    if df_entradas is not None and not df_entradas.empty:
        df_entradas_styled_html = df_entradas.style.apply(
            lambda x: ['font-weight: bold' if x.name in deb_cols_entradas else '' for _ in x],
            axis=0
        ).hide(axis="index").to_html(
            index=False,
            justify='center',
            classes='table table-striped table-bordered table-hover table-sm'
        )
        df_entradas_styled_html = df_entradas_styled_html.replace('<th></th>', '')
        df_entradas_styled_html = re.sub(r'BID_\d+', 'BID', df_entradas_styled_html)
        df_entradas_styled_html = re.sub(r'Duration_\d+', 'Duration', df_entradas_styled_html)
        df_entradas_styled_html = re.sub(r'Debênture_\d+', 'Debênture', df_entradas_styled_html)

        entradas_section = f"""
        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">
            Entradas no índice (debêntures incluídas hoje)
        </h2>
        {df_entradas_styled_html}
        """
    else:
        entradas_section = ""  # não mostra nada se não houver entradas

    # 5) HTML de Saídas (opcional)
    if df_saidas is not None and not df_saidas.empty:
        df_saidas_styled_html = df_saidas.style.apply(
            lambda x: ['font-weight: bold' if x.name in deb_cols_saidas else '' for _ in x],
            axis=0
        ).hide(axis="index").to_html(
            index=False,
            justify='center',
            classes='table table-striped table-bordered table-hover table-sm'
        )
        df_saidas_styled_html = df_saidas_styled_html.replace('<th></th>', '')
        df_saidas_styled_html = re.sub(r'BID_\d+', 'BID', df_saidas_styled_html)
        df_saidas_styled_html = re.sub(r'Duration_\d+', 'Duration', df_saidas_styled_html)
        df_saidas_styled_html = re.sub(r'Debênture_\d+', 'Debênture', df_saidas_styled_html)

        saídas_section = f"""
        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">
            Saídas do índice (debêntures excluídas hoje)
        </h2>
        {df_saidas_styled_html}
        """
    else:
        saídas_section = ""  # não mostra nada se não houver saídas

    # 6) Salvar os gráficos em arquivos
    p.save("grafico.png", dpi=300)
    p2.save("grafico2.png", dpi=300)
    p3.write_image("grafico3.png", width=1350, height=600, scale=3)
    p4.write_image("grafico4.png", width=1350, height=600, scale=3)

    img_path = os.path.abspath("grafico.png")
    img_path2 = os.path.abspath("grafico2.png")
    img_path3 = os.path.abspath("grafico3.png")
    img_path4 = os.path.abspath("grafico4.png")

    # 7) Montar o HTML final
    html_table = f"""
    <html>
    <head>
        <style>
            table {{
                width: 100%;
                border-collapse: collapse;
                font-family: Arial, sans-serif;
                font-size: 12px;
            }}
            th, td {{
                text-align: center;
                padding: 8px;
                word-wrap: break-word;
                max-width: 150px;
                overflow: hidden;
                text-overflow: ellipsis;
            }}
            th {{
                background-color: #003366;
                color: white;
                font-weight: bold;
            }}
            td {{
                color: black;
            }}
            tr:nth-child(even) {{
                background-color: #f2f2f2;
            }}
            tr:hover {{
                background-color: #ddd;
            }}
            td:first-child, th:first-child {{
                display: none;
            }}
        </style>
    </head>
    <body>
        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">Variação Diária</h2>
        {df_final_styled_html}
        <table>
            <tr>
                <td colspan="{len(df_final.columns)}" style="text-align: right; font-weight: bold; background-color: #003366; color: white">
                    Variação Diária da Taxa do Idex do JGP =  {variacao_indice_diario}
                </td>
            </tr>
        </table>

        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">Variação Semanal</h2>
        {df_final_semana_styled_html}
        <table>
            <tr>
                <td colspan="{len(df_final_semana.columns)}" style="text-align: right; font-weight: bold; background-color: #003366; color: white">
                    Variação Semanal da Taxa do Idex do JGP =  {variacao_indice_semanal}
                </td>
            </tr>
        </table>

        {entradas_section}
        {saídas_section}

        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">
            Variação Diária (em bps) do Idex JGP
        </h2>
        <div>
            <img src="cid:grafico_diario" alt="Gráfico da Variação Diária" style="width:600px; height:auto;">
        </div>

        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">
            Spread Médio Ponderado do Idex JGP
        </h2>
        <div>
            <img src="cid:grafico_diario2" alt="Gráfico da Variação Diária" style="width:600px; height:auto;">
        </div>

        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">
            Spread Idex JGP Infra Isento (NTNB) x Spread Idex JGP com IR (CDI)
        </h2>
        <div>
            <img src="cid:grafico_diario3" alt="Gráfico da Variação Diária" style="width:600px; height:auto;">
        </div>

        <h2 style="font-family: Arial, sans-serif; font-size: 14px; color: #003366;">
            Diferença de Spread Infra x CDI
        </h2>
        <div>
            <img src="cid:grafico_diario4" alt="Gráfico da Variação Diária" style="width:600px; height:auto;">
        </div>

    </body>
    </html>
    """

    # 8) Enviar por email via Outlook
    outlook = win32.Dispatch('Outlook.Application')
    mail = outlook.CreateItem(0)
    mail.To = '; '.join(emails)
    mail.Subject = 'Relatório de Variação do CDI - JGP'
    mail.HTMLBody = f"""
    <p>Prezado(a),</p>
    <p>Segue abaixo a tabela com os dados mais recentes do Idex da JGP:</p>
    {html_table}
    <p>Atenciosamente,</p>
    <p>Sua Equipe</p>
    """

    attachment = mail.Attachments.Add(Source=img_path)
    attachment.PropertyAccessor.SetProperty(
        "http://schemas.microsoft.com/mapi/proptag/0x3712001F",
        "grafico_diario"
    )
    attachment = mail.Attachments.Add(Source=img_path2)
    attachment.PropertyAccessor.SetProperty(
        "http://schemas.microsoft.com/mapi/proptag/0x3712001F",
        "grafico_diario2"
    )
    attachment = mail.Attachments.Add(Source=img_path3)
    attachment.PropertyAccessor.SetProperty(
        "http://schemas.microsoft.com/mapi/proptag/0x3712001F",
        "grafico_diario3"
    )
    attachment = mail.Attachments.Add(Source=img_path4)
    attachment.PropertyAccessor.SetProperty(
        "http://schemas.microsoft.com/mapi/proptag/0x3712001F",
        "grafico_diario4"
    )

    mail.Send()
    print("E-mail enviado com sucesso!")


def main():
    os.makedirs(output_dir, exist_ok=True)

    # Busca o link atualizado
    link_download = buscar_link_download(pagina_url)
    link_download2 = buscar_link_download(pagina_url_infra)

    if link_download:
        print(f"Link encontrado: {link_download}")
        path = baixar_arquivo(link_download, output_dir)
    else:
        print("Não foi possível encontrar o link de download. O programa será encerrado.")
        return

    if link_download2:
        print(f"Link encontrado: {link_download2}")
        path2 = baixar_arquivo2(link_download2, output_dir)
    else:
        print("Não foi possível encontrar o link de download. O programa será encerrado.")
        return

    # Análise de dados após o download
    (
        df_final,
        df_final_semana,
        df_entradas,
        df_saidas,
        var_dia,
        var_sem,
        p,
        p2,
        p3,
        p4
    ) = AnalyseData(path, path2)

    # Enviar e-mail com os dados
    enviar_email(
        df_final,
        df_final_semana,
        df_entradas,
        df_saidas,
        var_dia,
        var_sem,
        emails,
        p,
        p2,
        p3,
        p4
    )


if __name__ == "__main__":
    main()
