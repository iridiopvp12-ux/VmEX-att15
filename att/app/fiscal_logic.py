import logging
import time
import pandas as pd
import numpy as np
import FreeSimpleGUI as sg
from pathlib import Path
from typing import List, Dict, Optional

from .constants import MAPA_FINNFE, MAPA_CST_UNIFICADO
from .log_setup import setup_logging
from .reporter import gerar_relatorio_excel
from .sped import extrair_dados_sped


from .xml import processar_pasta_xml


from .rules import ler_regras_acumuladores, get_acumulador, check_cfop_status, calcular_status_geral


from .analysis import _executar_analise_detalhada_interna, _calcular_totalizadores_cfop_cst

def executar_analise_completa(
    caminho_sped: Path, pasta_xmls: Path, caminho_regras: Path, window: sg.Window, username: str,
    cfop_sem_credito_icms: List[str], cfop_sem_credito_ipi: List[str], tolerancia_valor: float,
    caminho_regras_detalhadas: Optional[Path] = None
) -> None:

    global df_itens_global
    try:
        logging.info(f"Análise iniciada pelo usuário: {username}.")

        # 1. Extração de dados (Lendo TODOS os blocos)
        # df_sped: C100, C500, D500 (Conciliação)
        # df_sped_itens: C170 (Itens)
        # df_sped_analitico_combinado: C190, D190, C590, D590 (Totalizadores)
        # df_sped_cte_d190: D190 (Aba Bruta CT-e)
        df_sped, df_sped_itens, df_sped_analitico_combinado, df_sped_cte_d190 = extrair_dados_sped(caminho_sped)

        # O processamento de XML ignora CT-e, focado apenas em NF-e
        df_xml = processar_pasta_xml(pasta_xmls, window)

        df_recon_relatorio = pd.DataFrame()
        df_itens_aba = pd.DataFrame()
        df_aliquota_aba = pd.DataFrame()
        total_problemas = 0

        # Processamento de regras (focado em NF-e e agora C500/D500)
        df_regras = ler_regras_acumuladores(caminho_regras)
        regras_map = df_regras.set_index(['CNPJ_CPF', 'CFOP'])['ACUMULADOR'].to_dict()

        # 2. Conciliação (C100, C500, D500 vs XML NF-e)
        logging.info('Cruzando dados SPED (C100, C500, D500) x XML (NF-e)...')

        # df_xml (left) só tem NF-e. df_sped (right) tem NF-e, Energia e Com.
        df_recon = pd.merge(df_xml, df_sped, on='CHV_NFE', how='outer', indicator=True)

        df_recon['SITUACAO_NOTA'] = np.select(
            [df_recon['_merge'] == 'left_only', df_recon['_merge'] == 'right_only'],
            ['FALTA NO SPED', 'FALTA XML'], # C500/D500 cairão em "FALTA XML"
            default='OK'
        )
        df_recon.drop(columns=['_merge'], inplace=True)

        # Colunas Numéricas (XML + SPED)
        numeric_cols = ['VL_DOC_XML', 'VL_DOC_SPED', 'ICMS_XML', 'ICMS_SPED', 'ICMS_ST_XML', 'ICMS_ST_SPED', 'FCP_ST_XML', 'FCP_ST_SPED', 'ICMS_SN_XML', 'ICMS_SN_SPED', 'ICMS_MONO_XML', 'ICMS_MONO_SPED', 'IPI_XML', 'IPI_SPED', 'IPI_DEVOL_XML', 'IPI_DEVOL_SPED', 'PIS_SPED', 'COFINS_SPED']
        # Colunas String (XML + SPED)
        string_cols = [ 'CHV_NFE', 'NUM_NF', 'CNPJ_EMITENTE', 'CFOP_XML', 'CFOP_SPED', 'CEST_XML', 'TIPO_NOTA', 'TIPO_NOTA_SPED' ]

        for col in numeric_cols:
            if col not in df_recon.columns: df_recon[col] = 0.0
        for col in string_cols:
             if col not in df_recon.columns: df_recon[col] = ''

        df_recon[numeric_cols] = df_recon[numeric_cols].fillna(0).round(2)
        df_recon[string_cols] = df_recon[string_cols].fillna('')

        # --- Lógica de Identificação (Pedido do Usuário) ---
        # Prioriza o TIPO_NOTA do XML. Se não tiver (FALTA XML), usa o TIPO_NOTA_SPED (C500/D500)
        df_recon['TIPO_NOTA'] = np.where(
            (df_recon['TIPO_NOTA'] == '') & (df_recon['TIPO_NOTA_SPED'] != ''),
            df_recon['TIPO_NOTA_SPED'],
            df_recon['TIPO_NOTA']
        )
        # --- Fim da Lógica ---

        df_recon.loc[(df_recon['SITUACAO_NOTA'] == 'OK') & (df_recon['CNPJ_EMITENTE'] == ''), 'SITUACAO_NOTA'] = 'SEM CNPJ NO XML'

        logging.info('Aplicando regras de acumuladores (NF-e, C500, D500)...')
        # A função get_acumulador já usa 'CFOP_SPED' se 'CFOP_XML' falhar, perfeito.
        df_recon['ACUMULADOR'] = df_recon.apply(get_acumulador, axis=1, regras_map=regras_map)


        df_recon['ICMS_TOTAL_XML'] = (df_recon['ICMS_XML'] + df_recon['ICMS_SN_XML']).round(2)
        df_recon['IPI_TOTAL_XML'] = (df_recon['IPI_XML'] + df_recon['IPI_DEVOL_XML']).round(2)

        logging.info("Ajustando IPI_SPED para notas de devolução...")
        condicao_devolucao_ipi = (
            (df_recon['IPI_XML'] == 0) &
            (df_recon['IPI_DEVOL_XML'] > 0) &
            (df_recon['IPI_TOTAL_XML'] == df_recon['IPI_DEVOL_XML'])
        )
        df_recon['IPI_SPED'] = np.where(
            condicao_devolucao_ipi,
            df_recon['IPI_TOTAL_XML'],
            df_recon['IPI_SPED']
        )

        df_recon['STATUS_CFOP'] = df_recon.apply(check_cfop_status, axis=1)
        impostos_a_verificar = ['ICMS', 'ICMS_ST', 'IPI', 'FCP_ST', 'ICMS_MONO']
        for imposto in impostos_a_verificar:
            sped_col, status_col = f'{imposto}_SPED', f'STATUS_{imposto}'; xml_col = f'{imposto}_XML'; xml_total_col = f'{imposto}_TOTAL_XML' if imposto in ['ICMS', 'IPI'] else xml_col
            if sped_col not in df_recon.columns: df_recon[sped_col] = 0.0
            if xml_total_col not in df_recon.columns: df_recon[xml_total_col] = df_recon[xml_col] if xml_col in df_recon.columns else 0.0
            cond_cfop_sem_credito = pd.Series(False, index=df_recon.index)
            cfop_sped_col_exists = 'CFOP_SPED' in df_recon.columns
            if imposto == 'ICMS' and cfop_sem_credito_icms and cfop_sped_col_exists:
                 cond_cfop_sem_credito = df_recon['CFOP_SPED'].apply(lambda x: isinstance(x, str) and any(cfop in x.split('/') for cfop in cfop_sem_credito_icms))
            elif imposto == 'IPI' and cfop_sem_credito_ipi and cfop_sped_col_exists:
                 cond_cfop_sem_credito = df_recon['CFOP_SPED'].apply(lambda x: isinstance(x, str) and any(cfop in x.split('/') for cfop in cfop_sem_credito_ipi))
            cond_valores_iguais = (df_recon[xml_total_col] - df_recon[sped_col]).abs() <= tolerancia_valor
            df_recon[status_col] = np.where(cond_valores_iguais | cond_cfop_sem_credito, 'OK', 'DIVERGENTE')

        cond_valor_divergente = (df_recon['VL_DOC_XML'] - df_recon['VL_DOC_SPED']).abs() > tolerancia_valor
        df_recon['STATUS_VALOR'] = np.where(cond_valor_divergente & (df_recon['SITUACAO_NOTA'] == 'OK'), 'DIVERGENTE', 'OK')

        # A lógica de PIS/COFINS (C100) não se aplica a C500/D500, mas eles terão BC 0, então PIS/COFINS Calc será 0.
        logging.info("Somando BC_PIS_COFINS_CALC dos itens (NF-e) para o total da nota...")
        if df_itens_global is not None and 'BC_PIS_COFINS_CALC' in df_itens_global.columns:
            df_itens_sum_bc = df_itens_global.groupby('CHV_NFE')['BC_PIS_COFINS_CALC'].sum().round(2).reset_index()
            df_recon = pd.merge(df_recon, df_itens_sum_bc, on='CHV_NFE', how='left')
            df_recon['BC_PIS_COFINS_CALC'] = df_recon['BC_PIS_COFINS_CALC'].fillna(0)
        else:
            logging.warning("df_itens_global ou BC_PIS_COFINS_CALC não encontrado. BC PIS/COFINS será 0.")
            df_recon['BC_PIS_COFINS_CALC'] = 0.0

        df_recon['BC_PIS_COFINS_CALC'] = df_recon['BC_PIS_COFINS_CALC'].apply(lambda x: max(x, 0))
        df_recon['PIS_CALC'] = (df_recon['BC_PIS_COFINS_CALC'] * 0.0165).round(2)
        df_recon['COFINS_CALC'] = (df_recon['BC_PIS_COFINS_CALC'] * 0.0760).round(2)

        # Compara PIS/COFINS Calculado (só NF-e) com PIS/COFINS SPED (NF-e, C500, D500)
        df_recon['STATUS_PIS'] = np.where((df_recon['PIS_CALC'] - df_recon['PIS_SPED']).abs() <= tolerancia_valor, 'OK', 'DIVERGENTE')
        df_recon['STATUS_COFINS'] = np.where((df_recon['COFINS_CALC'] - df_recon['COFINS_SPED']).abs() <= tolerancia_valor, 'OK', 'DIVERGENTE')

        # Ajuste: Se for C500/D500, o PIS/COFINS é "OK" se o SPED tiver valor e o XML (Calc) for 0.
        # Não, o usuário vai querer comparar o PIS_SPED (C500/D500) com 0.
        # Vamos marcar N/A para C500/D500
        cond_energia_com = df_recon['TIPO_NOTA_SPED'].str.contains("Energia|Comunicação")
        df_recon.loc[cond_energia_com, ['STATUS_PIS', 'STATUS_COFINS']] = 'N/A'


        status_cols_to_na = [col for col in df_recon.columns if col.startswith('STATUS_')]
        df_recon.loc[df_recon['SITUACAO_NOTA'] != 'OK', status_cols_to_na] = 'N/A'
        df_recon['STATUS_GERAL'] = df_recon.apply(calcular_status_geral, axis=1)

        # 3. Preparação dos Itens (C170)
        df_itens_final = df_itens_global.copy() if df_itens_global is not None else pd.DataFrame()

        if not df_itens_final.empty:
            def check_item_cfop(row: pd.Series) -> str:
                xml_cfop = str(row.get('CFOP', ''))
                sped_item_cfop = str(row.get('CFOP_SPED_ITEM', ''))
                if sped_item_cfop == 'N/A no SPED' or not sped_item_cfop: return 'REVISAR (Sem SPED)'
                if not xml_cfop: return 'REVISAR (Sem XML)'
                expected_sped_cfop = xml_cfop
                if xml_cfop.startswith('5'): expected_sped_cfop = '1' + xml_cfop[1:]
                elif xml_cfop.startswith('6'): expected_sped_cfop = '2' + xml_cfop[1:]
                elif xml_cfop.startswith('7'): expected_sped_cfop = '3' + xml_cfop[1:]
                return 'OK' if sped_item_cfop == expected_sped_cfop else 'DIVERGENTE'

            if not df_sped_itens.empty: # Se C170 foi encontrado
                logging.info("Cruzando itens XML x SPED (C170) usando N_ITEM...")
                df_itens_final = pd.merge(df_itens_final, df_sped_itens,
                                        left_on=['CHV_NFE', 'N_ITEM'],
                                        right_on=['CHV_NFE', 'N_ITEM_SPED'],
                                        how='left')

                df_itens_final.drop(columns=['N_ITEM_SPED', 'COD_PROD_SPED'], inplace=True, errors='ignore')

                sped_c170_cols = ['CFOP_SPED_ITEM', 'CST_ICMS_SPED_ITEM', 'VL_OPR_SPED_ITEM', 'VL_BC_ICMS_SPED_ITEM',
                                    'VL_ICMS_SPED_ITEM', 'VL_BC_ICMS_ST_SPED_ITEM', 'VL_ICMS_ST_SPED_ITEM', 'VLR_IPI_SPED_ITEM']
                for col in sped_c170_cols:
                    if col not in df_itens_final.columns: df_itens_final[col] = np.nan

                df_itens_final['CFOP_SPED_ITEM'] = df_itens_final['CFOP_SPED_ITEM'].fillna('N/A no SPED')
                df_itens_final[sped_c170_cols[1:]] = df_itens_final[sped_c170_cols[1:]].fillna(0.0)

            else:
                logging.warning("Itens SPED (C170) não encontrados. CFOP do item ficará 'N/A'.")
                df_itens_final['CFOP_SPED_ITEM'] = 'N/A no SPED'
                df_itens_final['VLR_IPI_SPED_ITEM'] = 0.0

            logging.info("Calculando status do CFOP a nível de item (NF-e)...")
            df_itens_final['STATUS_CFOP_ITEM'] = df_itens_final.apply(check_item_cfop, axis=1)

            if caminho_regras_detalhadas and not df_itens_final.empty:
                logging.info("Iniciando análise detalhada opcional (PROCV NF-e)...")
                try: df_itens_final = _executar_analise_detalhada_interna(df_itens_final, caminho_regras_detalhadas)
                except Exception as e: logging.warning(f"Falha na análise detalhada: {e}. Colunas das regras não adicionadas.")

            if not df_itens_final.empty and not df_recon.empty:
                recon_cols_to_merge = [
                    'CHV_NFE', 'NUM_NF', 'ACUMULADOR', 'SITUACAO_NOTA', 'STATUS_GERAL', 'TIPO_NOTA',
                    'STATUS_VALOR', 'VL_DOC_XML', 'VL_DOC_SPED', 'STATUS_CFOP',
                    'STATUS_ICMS', 'ICMS_SPED', 'ICMS_TOTAL_XML',
                    'STATUS_ICMS_ST', 'ICMS_ST_SPED', 'ICMS_ST_XML',
                    'STATUS_FCP_ST', 'FCP_ST_SPED', 'FCP_ST_XML',
                    'STATUS_IPI', 'IPI_TOTAL_XML',
                    'STATUS_ICMS_MONO', 'ICMS_MONO_SPED', 'ICMS_MONO_XML',
                    'STATUS_PIS', 'PIS_CALC', 'PIS_SPED',
                    'STATUS_COFINS', 'COFINS_CALC', 'COFINS_SPED', 'ICMS_SN_XML'
                ]
                cols_existentes_em_recon = [col for col in recon_cols_to_merge if col in df_recon.columns]
                cols_to_drop_from_itens = [
                    col for col in cols_existentes_em_recon
                    if col in df_itens_final.columns and
                    col not in ['CHV_NFE', 'BC_PIS_COFINS_CALC', 'PIS_CALC', 'COFINS_CALC']
                ]
                if cols_to_drop_from_itens:
                    df_itens_final = df_itens_final.drop(columns=cols_to_drop_from_itens)
                df_itens_final = pd.merge(
                    df_itens_final,
                    df_recon[cols_existentes_em_recon],
                    on='CHV_NFE',
                    how='left',
                    suffixes=('_ITEM', '_TOTAL_NOTA')
                )
                df_itens_final.rename(columns={
                    'BC_PIS_COFINS_CALC_ITEM': 'BC_PIS_COFINS_CALC', 'PIS_CALC_ITEM': 'PIS_CALC',
                    'COFINS_CALC_ITEM': 'COFINS_CALC', 'PIS_SPED_ITEM': 'PIS_SPED',
                    'COFINS_SPED_ITEM': 'COFINS_SPED', 'BC_PIS_COFINS_CALC_TOTAL_NOTA': 'BC_PIS_COFINS_CALC_TOTAL',
                    'PIS_CALC_TOTAL_NOTA': 'PIS_CALC_TOTAL', 'COFINS_CALC_TOTAL_NOTA': 'COFINS_CALC_TOTAL',
                    'PIS_SPED_TOTAL_NOTA': 'PIS_SPED_TOTAL', 'COFINS_SPED_TOTAL_NOTA': 'COFINS_SPED_TOTAL'
                }, inplace=True)
                cols_preencher = [col for col in cols_existentes_em_recon if col != 'CHV_NFE']
                cols_preencher.extend(['PIS_CALC_TOTAL', 'COFINS_CALC_TOTAL', 'PIS_SPED_TOTAL', 'COFINS_SPED_TOTAL'])
                for col in cols_preencher:
                    if col in df_itens_final.columns:
                        if pd.api.types.is_numeric_dtype(df_itens_final[col]):
                            df_itens_final[col] = df_itens_final[col].fillna(0)
                        else:
                            df_itens_final[col] = df_itens_final[col].fillna('')

                logging.info("Calculando impostos proporcionais a nível de item (NF-e)...")
                df_itens_final['VLR_PROD'] = pd.to_numeric(df_itens_final['VLR_PROD'], errors='coerce').fillna(0)
                df_itens_final['VL_DOC_XML'] = pd.to_numeric(df_itens_final['VL_DOC_XML'], errors='coerce').fillna(0)
                df_itens_final['TAXA_PROPORCAO_ITEM'] = np.where(
                    df_itens_final['VL_DOC_XML'] > 0,
                    df_itens_final['VLR_PROD'] / df_itens_final['VL_DOC_XML'],
                    0
                )
                colunas_para_prorratear = [
                    'ICMS_SPED', 'ICMS_ST_SPED', 'ICMS_ST_XML', 'FCP_ST_SPED', 'FCP_ST_XML',
                    'ICMS_MONO_SPED', 'ICMS_MONO_XML', 'PIS_SPED_TOTAL', 'COFINS_SPED_TOTAL'
                ]
                for col in colunas_para_prorratear:
                    if col in df_itens_final.columns:
                        df_itens_final[col] = pd.to_numeric(df_itens_final[col], errors='coerce').fillna(0)
                        novo_nome_col = col.replace('_TOTAL', '')
                        df_itens_final[novo_nome_col] = (df_itens_final[col] * df_itens_final['TAXA_PROPORCAO_ITEM']).round(2)
                        if novo_nome_col != col:
                            df_itens_final.drop(columns=[col], inplace=True, errors='ignore')
                df_itens_final.drop(columns=['TAXA_PROPORCAO_ITEM'], inplace=True, errors='ignore')
                df_itens_final.drop(columns=['PIS_CALC_TOTAL', 'COFINS_CALC_TOTAL'], inplace=True, errors='ignore')
                if 'ICMS_TOTAL_XML' in df_itens_final.columns and 'VLR_ICMS' in df_itens_final.columns:
                    df_itens_final['ICMS_TOTAL_XML'] = df_itens_final['VLR_ICMS']
                if 'BC_PIS_COFINS_CALC' in df_itens_final.columns:
                    df_itens_final['PIS_CALC'] = (df_itens_final['BC_PIS_COFINS_CALC'] * 0.0165).round(2)
                    df_itens_final['COFINS_CALC'] = (df_itens_final['BC_PIS_COFINS_CALC'] * 0.0760).round(2)
                else:
                    df_itens_final['PIS_CALC'] = 0.0
                    df_itens_final['COFINS_CALC'] = 0.0
                if 'MVA ORIGINAL' in df_itens_final.columns:
                    df_itens_final['MVA ORIGINAL'] = pd.to_numeric(df_itens_final['MVA ORIGINAL'], errors='coerce').fillna(0)
                if 'VLR_ICMS' in df_itens_final.columns and 'VLR_ICMS_SN' in df_itens_final.columns and 'VLR_ICMS_MONO' in df_itens_final.columns:
                    df_itens_final['VLR_ICMS'] = pd.to_numeric(df_itens_final['VLR_ICMS'], errors='coerce').fillna(0)
                    df_itens_final['VLR_ICMS_SN'] = pd.to_numeric(df_itens_final['VLR_ICMS_SN'], errors='coerce').fillna(0)
                    df_itens_final['VLR_ICMS_MONO'] = pd.to_numeric(df_itens_final['VLR_ICMS_MONO'], errors='coerce').fillna(0)
                    df_itens_final['VLR_ICMS_TOTAL_ITEM'] = (df_itens_final['VLR_ICMS'] + df_itens_final['VLR_ICMS_SN'] + df_itens_final['VLR_ICMS_MONO']).round(2)
                else:
                    df_itens_final['VLR_ICMS_TOTAL_ITEM'] = df_itens_final['VLR_ICMS'] if 'VLR_ICMS' in df_itens_final.columns else 0.0
                if 'VL_DOC_XML' in df_itens_final.columns and 'VL_DOC_SPED' in df_itens_final.columns:
                    df_itens_final['DIF_VALOR_TOTAL'] = (df_itens_final['VL_DOC_XML'] - df_itens_final['VL_DOC_SPED']).round(2)
                else:
                    df_itens_final['DIF_VALOR_TOTAL'] = 0.0

        # Aba 'Conciliacao'
        colunas_relatorio = [
            'STATUS_GERAL', 'SITUACAO_NOTA', 'CHV_NFE', 'NUM_NF', 'CNPJ_EMITENTE', 'ACUMULADOR',
            'TIPO_NOTA', 'STATUS_VALOR', 'VL_DOC_XML', 'VL_DOC_SPED',
            'STATUS_CFOP', 'CFOP_XML', 'CFOP_SPED', 'CEST_XML',
            'STATUS_ICMS', 'ICMS_TOTAL_XML', 'ICMS_SPED',
            'STATUS_ICMS_ST', 'ICMS_ST_XML', 'ICMS_ST_SPED',
            'STATUS_FCP_ST', 'FCP_ST_XML', 'FCP_ST_SPED',
            'STATUS_IPI', 'IPI_TOTAL_XML', 'IPI_SPED',
            'STATUS_ICMS_MONO', 'ICMS_MONO_XML', 'ICMS_MONO_SPED',
            'BC_PIS_COFINS_CALC', 'STATUS_PIS', 'PIS_CALC', 'PIS_SPED',
            'STATUS_COFINS', 'COFINS_CALC', 'COFINS_SPED',
        ]
        if not df_recon.empty:
            df_recon_relatorio = df_recon[[col for col in colunas_relatorio if col in df_recon.columns]]
            if 'STATUS_GERAL' in df_recon.columns:
                total_problemas = df_recon['STATUS_GERAL'].apply(lambda x: isinstance(x, str) and x != 'OK' and x != 'N/A').sum()

        # Aba 'Itens_XML'
        if not df_itens_final.empty:
            colunas_itens_xml = [
                'STATUS_GERAL', 'SITUACAO_NOTA', 'TIPO_NOTA', 'CHV_NFE', 'NUM_NF', 'CNPJ_EMITENTE', 'ACUMULADOR', 'N_ITEM',
                'TIPO_DESTINATARIO',
                'COD_PROD', 'DESC_PROD', 'NCM', 'CEST',
                'STATUS_CFOP_ITEM', 'CFOP', 'CFOP_SPED_ITEM', 'CST_ICMS_SPED_ITEM',
                'STATUS_VALOR', 'VL_DOC_XML', 'VL_DOC_SPED', 'DIF_VALOR_TOTAL', 'cBenef',
                'QTD', 'UNID', 'VLR_UNIT', 'VLR_PROD', 'DESPESA_XML',
                'VLR_ICMS_TOTAL_ITEM', 'VLR_BC_ICMS_XML', 'pICMS_XML',
                'VLR_IPI', 'VLR_ICMS_MONO', 'BC_PIS_COFINS_CALC',
                'VL_OPR_SPED_ITEM', 'VL_BC_ICMS_SPED_ITEM', 'VL_ICMS_SPED_ITEM', 'VL_BC_ICMS_ST_SPED_ITEM', 'VL_ICMS_ST_SPED_ITEM',
                'STATUS_ICMS', 'ICMS_SPED',
                'STATUS_ICMS_ST', 'ICMS_ST_XML', 'ICMS_ST_SPED',
                'STATUS_FCP_ST', 'FCP_ST_XML', 'FCP_ST_SPED',
                'STATUS_IPI', 'VLR_IPI_SPED_ITEM',
                'STATUS_PIS', 'PIS_CALC', 'PIS_SPED', 'STATUS_COFINS', 'COFINS_CALC', 'COFINS_SPED',
                'PRODUTO', 'ST', 'REGIME_PIS_COFINS', 'MVA ORIGINAL'
            ]
            colunas_itens_existentes = [col for col in colunas_itens_xml if col in df_itens_final.columns]
            df_itens_aba = df_itens_final[colunas_itens_existentes].copy()
            df_itens_aba.rename(columns={'VLR_IPI_SPED_ITEM': 'IPI_SPED (Item C170)'}, inplace=True)

        # Aba 'Aliquota_XML'
        if not df_itens_final.empty and caminho_regras_detalhadas:
            colunas_aliquota_xml = [
                'NUM_NF', 'TIPO_NOTA', 'COD_PROD', 'DESC_PROD', 'NCM', 'CEST', 'cBenef',
                'CFOP', 'CFOP_SPED_ITEM', 'VLR_TOTAL_NF', 'VLR_PROD',
                'CST_ICMS_XML', 'VLR_BC_ICMS_XML', 'VLR_ICMS', 'VLR_ICMS_ST', 'pICMS_XML'
            ]
            regras_ncm_cols = ['PRODUTO', 'ST', 'REGIME_PIS_COFINS', 'MVA ORIGINAL']
            for col in regras_ncm_cols:
                if col in df_itens_final.columns:
                    colunas_aliquota_xml.append(col)

            colunas_aliq_existentes = [col for col in colunas_aliquota_xml if col in df_itens_final.columns]
            df_aliquota_aba = df_itens_final[colunas_aliq_existentes].copy()

            rename_map = {
                'VLR_ICMS_TOTAL_ITEM': 'VLR_ICMS_SOMA_SN',
                'VLR_ICMS': 'VLR_ICMS',
                'pICMS_XML': 'Aliquota ICMS (XML)',
                'PRODUTO': 'Produto (Regra)',
                'REGIME_PIS_COFINS': 'Regime PIS/COFINS (Regra)',
                'MVA ORIGINAL': 'MVA Original (Regra)'
            }
            actual_rename_map = {k: v for k, v in rename_map.items() if k in df_aliquota_aba.columns}
            df_aliquota_aba.rename(columns=actual_rename_map, inplace=True)
            df_aliquota_aba.drop_duplicates(inplace=True)

        # --- Fim do Bloco de NF-e ---

        logging.info("Calculando totalizadores combinados (NF-e, CT-e, Energia, Com)...")

        df_totalizadores_cst = _calcular_totalizadores_cfop_cst(df_sped_analitico_combinado)

        # --- SEPARANDO EM ENTRADA E SAÍDA (TUDO) ---
        if not df_totalizadores_cst.empty:
            cfop_str = df_totalizadores_cst['CFOP (SPED)'].astype(str)
            df_totalizadores_entrada = df_totalizadores_cst[cfop_str.str.startswith(('1', '2', '3'))].copy()
            df_totalizadores_saida = df_totalizadores_cst[cfop_str.str.startswith(('5', '6', '7'))].copy()
        else:
            df_totalizadores_entrada = pd.DataFrame()
            df_totalizadores_saida = pd.DataFrame()


        # 7. Definir o caminho de saída
        caminho_saida = caminho_sped.parent / f'Relatorio_Conciliacao_Fiscal_{time.strftime("%Y%m%d_%H%M%S")}.xlsx'
        logging.info(f"Gerando relatório em Excel (motor openpyxl): {caminho_saida}")

        gerar_relatorio_excel(
            caminho_saida,
            df_recon_relatorio,
            df_itens_aba,
            df_aliquota_aba,
            df_totalizadores_entrada,
            df_totalizadores_saida,
            df_sped_cte_d190 # <-- Passando Aba CT-e Bruto (limpa)
        )

        logging.info("Relatório Excel (openpyxl v2) gerado com sucesso.")
        window.write_event_value('-THREAD_DONE-', (caminho_saida, total_problemas))

    except Exception as e:
        logging.exception("Ocorreu uma falha crítica na análise (motor openpyxl v2).")
        window.write_event_value('-THREAD_ERROR-', f"(openpyxl v2) {type(e).__name__}: {e}")