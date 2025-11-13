import logging
import pandas as pd
import numpy as np
from pathlib import Path
from typing import Optional

from .constants import MAPA_CST_UNIFICADO

def _executar_analise_detalhada_interna(df_itens_xml: pd.DataFrame, arquivo_excel_regras: Path) -> pd.DataFrame:
    logging.info(f"Iniciando cruzamento detalhado com: {arquivo_excel_regras.name}")
    df_regras_detalhadas: Optional[pd.DataFrame] = None
    try:
        if not arquivo_excel_regras.exists(): raise FileNotFoundError(f"Arquivo de regras detalhadas não encontrado: {arquivo_excel_regras}")
        try: df_regras_detalhadas = pd.read_excel(arquivo_excel_regras, sheet_name='Planilha1')
        except Exception:
            try: df_regras_detalhadas = pd.read_excel(arquivo_excel_regras); logging.warning(f"'Planilha1' não encontrada. Lendo a primeira aba.")
            except Exception as e_inner: raise ValueError(f"Erro ao ler o arquivo de regras Excel: {e_inner}")
        if df_regras_detalhadas is None or df_regras_detalhadas.empty: raise ValueError("Arquivo de regras detalhadas vazio ou inválido.")
        logging.info(f"[DEBUG] Colunas originais lidas das regras: {df_regras_detalhadas.columns.tolist()}")
        df_regras_detalhadas.columns = df_regras_detalhadas.columns.str.strip()
        logging.info(f"[DEBUG] Colunas das regras após limpeza (.strip()): {df_regras_detalhadas.columns.tolist()}")
        if 'NCM' not in df_regras_detalhadas.columns: raise ValueError("Coluna 'NCM' não encontrada no arquivo de regras detalhadas.")
        df_itens_xml['NCM'] = df_itens_xml['NCM'].astype(str).str.strip()
        df_regras_detalhadas['NCM'] = df_regras_detalhadas['NCM'].astype(str).str.strip()
        if df_regras_detalhadas.duplicated(subset=['NCM']).any():
            logging.warning("NCMs duplicados encontrados nas regras. Mantendo apenas a primeira ocorrência.")
            df_regras_detalhadas.drop_duplicates(subset=['NCM'], keep='first', inplace=True)
        colunas_regras_para_usar = ['NCM', 'PRODUTO', 'ST', 'CST PIS/COFINS', 'MVA ORIGINAL']
        colunas_regras_existentes = [col for col in colunas_regras_para_usar if col in df_regras_detalhadas.columns]
        logging.info(f"[DEBUG] Colunas selecionadas das regras para o merge: {colunas_regras_existentes}")
        df_analise = pd.merge(df_itens_xml, df_regras_detalhadas[colunas_regras_existentes], on='NCM', how='left', suffixes=('_XML', '_REGRA'))
        logging.info(f"[DEBUG] Colunas no dataframe após o merge: {df_analise.columns.tolist()}")
        coluna_regras_pis_original = 'CST PIS/COFINS'
        if coluna_regras_pis_original in df_analise.columns:
            logging.info(f"Traduzindo a coluna '{coluna_regras_pis_original}'...")
            df_analise[coluna_regras_pis_original] = df_analise[coluna_regras_pis_original].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
            conditions = [df_analise[coluna_regras_pis_original] == '4', df_analise[coluna_regras_pis_original] == '6', df_analise[coluna_regras_pis_original] == '-']
            choices = ['MONOFÁSICO', 'ALÍQUOTA 0', 'NORMAL']
            df_analise['REGIME_PIS_COFINS'] = np.select(conditions, choices, default='NORMAL')
            df_analise.loc[df_analise[coluna_regras_pis_original].isna() | (df_analise[coluna_regras_pis_original] == ''), 'REGIME_PIS_COFINS'] = 'N/A'
            df_analise['REGIME_PIS_COFINS'] = df_analise['REGIME_PIS_COFINS'].fillna('N/A')
        else:
            logging.warning(f"Coluna '{coluna_regras_pis_original}' não encontrada nas regras. Tradução PIS/COFINS ignorada."); df_analise['REGIME_PIS_COFINS'] = 'N/A'
        logging.info("Merge detalhado (PROCV por NCM) aplicado.")
        return df_analise
    except Exception as e:
        logging.error(f"Erro durante a análise detalhada interna: {e}")
        return df_itens_xml

def _calcular_totalizadores_cfop_cst(df_analitico_combinado: pd.DataFrame) -> pd.DataFrame:
    """
    Calcula o totalizador CONSOLIDADO por CFOP (SPED), CST (SPED) e Alíquota (SPED),
    e traduz o CST para sua descrição legal.
    FONTE: SPED C190, D190, C590, D590 combinados.
    """

    if df_analitico_combinado is None or df_analitico_combinado.empty:
        logging.warning("DataFrame analítico (C190/D190/C590/D590) vazio. Não é possível calcular totalizadores.")
        return pd.DataFrame() # Retorna DF vazio

    df_calc = df_analitico_combinado.copy()

    # 1. Preparação/Limpeza (Garante que as colunas SPED existam)
    sped_value_cols = ['VL_OPR_SPED_ITEM', 'VL_BC_ICMS_SPED_ITEM', 'VL_ICMS_SPED_ITEM', 'VL_BC_ICMS_ST_SPED_ITEM', 'VL_ICMS_ST_SPED_ITEM', 'VLR_IPI_SPED_ITEM']
    for col in sped_value_cols:
        if col not in df_calc.columns:
            df_calc[col] = 0.0
        else:
            df_calc[col] = pd.to_numeric(df_calc[col], errors='coerce').fillna(0.0)

    if 'CFOP_SPED_ITEM' not in df_calc.columns: df_calc['CFOP_SPED_ITEM'] = 'N/A'
    if 'CST_ICMS_SPED_ITEM' not in df_calc.columns: df_calc['CST_ICMS_SPED_ITEM'] = 'N/A'
    # --- Coluna de Alíquota (Agora usada no GroupBy) ---
    if 'ALIQ_ICMS_SPED_ITEM' not in df_calc.columns: df_calc['ALIQ_ICMS_SPED_ITEM'] = 0.0
    else: df_calc['ALIQ_ICMS_SPED_ITEM'] = pd.to_numeric(df_calc['ALIQ_ICMS_SPED_ITEM'], errors='coerce').fillna(0.0)

    # Garante que CFOP e CST sejam strings
    df_calc['CFOP_SPED_ITEM'] = df_calc['CFOP_SPED_ITEM'].astype(str).str.strip()
    df_calc['CST_ICMS_SPED_ITEM'] = df_calc['CST_ICMS_SPED_ITEM'].astype(str).str.strip()

    # 2. Chaves de Agrupamento: 'CFOP_SPED_ITEM', 'CST_ICMS_SPED_ITEM' E 'ALIQ_ICMS_SPED_ITEM'
    group_cols = ['CFOP_SPED_ITEM', 'CST_ICMS_SPED_ITEM', 'ALIQ_ICMS_SPED_ITEM']

    # 3. Agregações (Soma e contagem de documentos)
    # A agregação de alíquota customizada foi removida
    df_totalizadores = df_calc.groupby(group_cols).agg(
        QTD_DOCUMENTOS=('CHV_NFE', pd.Series.nunique),
        Total_Operacao=('VL_OPR_SPED_ITEM', 'sum'),
        Base_de_Calculo_ICMS=('VL_BC_ICMS_SPED_ITEM', 'sum'),
        Total_ICMS=('VL_ICMS_SPED_ITEM', 'sum'),
        Base_de_Calculo_ICMS_ST=('VL_BC_ICMS_ST_SPED_ITEM', 'sum'),
        Total_ICMS_ST=('VL_ICMS_ST_SPED_ITEM', 'sum'),
        Total_IPI=('VLR_IPI_SPED_ITEM', 'sum'),
    ).reset_index()

    # 4. Cálculo da Alíquota ICMS (Solicitação do Usuário: Total ICMS / (Total Operação - IPI - ICMS ST))
    nova_base_calculo = (
        df_totalizadores['Total_Operacao'] -
        df_totalizadores['Total_IPI'] -
        df_totalizadores['Total_ICMS_ST']
    )

    df_totalizadores['Alíquota ICMS'] = np.where(
        nova_base_calculo > 0, # Proteção contra divisão por zero
        (df_totalizadores['Total_ICMS'] / nova_base_calculo) * 100, # Alíquota em %
        0.0
    ).round(2)

    # 5. Renomear e Reordenar
    df_final = df_totalizadores.rename(columns={
        'CFOP_SPED_ITEM': 'CFOP (SPED)',
        'CST_ICMS_SPED_ITEM': 'CST (SPED)',
        'ALIQ_ICMS_SPED_ITEM': 'Alíquota (SPED)', # ★ Coluna de agrupamento renomeada ★
        'QTD_DOCUMENTOS': 'QTD Documentos',
        'Total_Operacao': 'Total Operação',
        'Base_de_Calculo_ICMS': 'Base de Cálculo ICMS',
        'Total_ICMS': 'Total ICMS',
        'Base_de_Calculo_ICMS_ST': 'Base de Cálculo ICMS ST',
        'Total_ICMS_ST': 'Total ICMS ST',
        'Total_IPI': 'Total IPI'
    })

    # --- TRADUÇÃO DAS REGRAS DO CST (USANDO MAPA CORRIGIDO) ---
    df_final['CST (SPED)'] = df_final['CST (SPED)'].astype(str).str.strip()
    df_final['Descricao CST'] = df_final['CST (SPED)'].map(MAPA_CST_UNIFICADO).fillna(df_final['CST (SPED)'])

    # --- COLUNAS ORDENADAS ATUALIZADAS ---
    colunas_ordenadas = [
        'CFOP (SPED)',
        'CST (SPED)',
        'Descricao CST',
        'Alíquota (SPED)',     # ★ Coluna do SPED (Agrupada)
        'Alíquota ICMS',       # ★ Coluna Calculada (Sua fórmula)
        'Total Operação', 'Base de Cálculo ICMS',
        'Total ICMS', 'Base de Cálculo ICMS ST', 'Total ICMS ST', 'Total IPI',
        'QTD Documentos'
    ]
    # Filtra caso alguma coluna não exista (pouco provável)
    df_final = df_final[[col for col in colunas_ordenadas if col in df_final.columns]]

    # 6. Arredondamento
    cols_to_round = ['Total Operação', 'Base de Cálculo ICMS', 'Total ICMS', 'Base de Cálculo ICMS ST', 'Total ICMS ST', 'Total IPI']
    for col in cols_to_round:
        if col in df_final.columns: df_final[col] = df_final[col].round(2)

    return df_final.sort_values(by=['CFOP (SPED)', 'CST (SPED)', 'Alíquota (SPED)'])
