import logging
import time
import os
import xml.etree.ElementTree as ET
import pandas as pd
import numpy as np
import FreeSimpleGUI as sg
from pathlib import Path
from typing import List, Tuple, Any, Dict, Optional, IO

# --- NOVAS IMPORTAÇÕES PARA O MOTOR OPENPYXL ---
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
# --- FIM DAS NOVAS IMPORTAÇÕES ---

df_itens_global: Optional[pd.DataFrame] = None

MAPA_FINNFE = {
    '1': 'Normal',
    '2': 'Complementar',
    '3': 'Ajuste',
    '4': 'Devolução'
}

# --- MAPA DE TRADUÇÃO DAS REGRAS DO CST (CORRIGIDO) ---
# Tabela B - Tributação do ICMS (Regime Normal - Lucro Real/Presumido)
MAPA_TRIBUTACAO_ICMS = {
    '00': '00 - Tributada integralmente',
    '10': '10 - Tributada e com cobrança do ICMS por ST',
    '20': '20 - Com redução de base de cálculo',
    '30': '30 - Isenta/Não tributada e com cobrança do ICMS por ST',
    '40': '40 - Isenta',
    '41': '41 - Não tributada',
    '50': '50 - Suspensão',
    '51': '51 - Diferimento',
    '60': '60 - ICMS cobrado anteriormente por ST',
    '70': '70 - Com redução de BC e cobrança do ICMS por ST',
    '90': '90 - Outras'
}
# Tabela B - CSOSN (Simples Nacional)
MAPA_CSOSN = {
    '101': '101 - Tributada pelo Simples Nacional com permissão de crédito',
    '102': '102 - Tributada pelo Simples Nacional sem permissão de crédito',
    '103': '103 - Isenção do ICMS no Simples Nacional (faixa de receita)',
    '201': '201 - Tributada pelo Simples Nacional com permissão de crédito e com ST',
    '202': '202 - Tributada pelo Simples Nacional sem permissão de crédito e com ST',
    '203': '203 - Isenção do ICMS no Simples Nacional (faixa de receita) e com ST',
    '300': '300 - Imune',
    '400': '400 - Não tributada pelo Simples Nacional',
    '500': '500 - ICMS cobrado anteriormente por ST (substituto) ou antecipação',
    '900': '900 - Outros'
}

def criar_mapa_cst_completo():
    mapa_completo = {}
    for k, v in MAPA_CSOSN.items():
        mapa_completo[k] = v
    for origem in range(9): # 0 a 8
        for cst, desc in MAPA_TRIBUTACAO_ICMS.items():
            chave = f"{origem}{cst}"
            if chave not in mapa_completo:
                mapa_completo[chave] = desc
    return mapa_completo

MAPA_CST_UNIFICADO = criar_mapa_cst_completo()
# --- FIM DO MAPA ---


class MultilineHandler(logging.Handler):
    """Handler do Logging para enviar logs para um elemento Multiline do PySimpleGUI."""
    def __init__(self, multiline_element: sg.Multiline):
        super().__init__()
        self.multiline = multiline_element

    def emit(self, record: logging.LogRecord) -> None:
        msg = self.format(record)
        try:
            if self.multiline and self.multiline.Widget:
                self.multiline.update(f'{msg}\n', append=True, text_color_for_value='white')
        except Exception as e:
            print(f"Error updating GUI log: {e}")
            pass

def setup_logging(base_path: Path, multiline_element: Optional[sg.Multiline] = None, username: Optional[str] = None) -> Optional[Path]:
    logs_dir: Path = base_path / 'Logs_Analisador'
    log_filename_path: Optional[Path] = None
    try:
        logs_dir.mkdir(parents=True, exist_ok=True)
        timestamp = time.strftime("%Y-%m-%d_%H-%M-%S")
        log_filename = f'analise_{username or "unknown"}_{timestamp}.log'
        log_filename_path = logs_dir / log_filename
    except OSError as e:
        sg.popup_error(f"Não foi possível criar a pasta de logs.\nVerifique as permissões da pasta.\nCaminho: {logs_dir}\nErro: {e}", title="Erro de Log")
    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    if logger.hasHandlers(): logger.handlers.clear()
    if log_filename_path:
        try:
            file_handler = logging.FileHandler(log_filename_path, encoding='utf-8')
            file_formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
            file_handler.setFormatter(file_formatter)
            logger.addHandler(file_handler)
        except IOError as e:
            sg.popup_error(f"Não foi possível escrever no arquivo de log: {e}", title="Erro de Log")
            log_filename_path = None
    if multiline_element:
        multiline_handler = MultilineHandler(multiline_element)
        multiline_formatter = logging.Formatter('[%(asctime)s] %(message)s', '%H:%M:%S')
        multiline_handler.setFormatter(multiline_formatter)
        logger.addHandler(multiline_handler)
    if username: logging.info(f"Usuário '{username}' iniciou a sessão no programa.")
    return log_filename_path

# --- ATUALIZADO (1/6): Lendo C100/C190, D100/D190, C500/C590, D500/D590 ---
def _processar_linhas_sped(
    f: IO[Any], 
    dados_completos: List[Dict], 
    dados_itens_sped: List[Dict], 
    dados_analiticos_sped: List[Dict],
    dados_cte_sped_d190: List[Dict] 
) -> None:
    """Função auxiliar para processar as linhas de um arquivo SPED aberto."""
    
    # --- Variáveis de Estado (para rastrear o "pai" atual) ---
    # Bloco C (NF-e)
    current_invoice_data: Dict[str, Any] = {}
    current_cfops_nfe: set[str] = set()
    current_chv_nfe: str = ''
    # Bloco D (CT-e)
    current_chv_cte: str = ''
    # Bloco C (Energia)
    current_chv_energia: str = ''
    # Bloco D (Comunicação)
    current_chv_comunicacao: str = ''
    # --- Fim Variáveis de Estado ---

    for linha in f:
        campos = linha.strip().split('|')
        reg_type = campos[1] if len(campos) > 1 else None
        
        # --- Lógica Bloco C (NF-e Mercadorias) ---
        if reg_type == 'C100':
            # Salva a nota anterior (C100)
            if current_invoice_data:
                current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops_nfe))) if current_cfops_nfe else ''
                dados_completos.append(current_invoice_data)
            
            # Limpa TODOS os estados anteriores (NF-e, CT-e, Energia, Com)
            current_cfops_nfe = set(); current_chv_nfe = ''
            current_chv_cte = ''; current_chv_energia = ''; current_chv_comunicacao = ''
            
            # Processa C100 (NF-e)
            if len(campos) > 27:
                current_invoice_data = {
                    'CHV_NFE': campos[9], 'VL_DOC_SPED': campos[12], 
                    'ICMS_SPED': campos[22], 'ICMS_ST_SPED': campos[23], 
                    'IPI_SPED': campos[25], 'PIS_SPED': campos[26], 'COFINS_SPED': campos[27], 
                    'FCP_ST_SPED': '0,00', 'IPI_DEVOL_SPED': '0,00', 
                    'ICMS_SN_SPED': '0,00', 'ICMS_MONO_SPED': '0,00',
                    'TIPO_NOTA_SPED': '' # NF-e normal, tipo vem do XML
                }
                current_chv_nfe = campos[9] 
            else: current_invoice_data = {}
                
        elif reg_type == 'C170' and current_chv_nfe: # Filho do C100
            if len(campos) > 11 and campos[11]: current_cfops_nfe.add(campos[11])
            # (Lógica C170 para aba Itens) ...
            if len(campos) > 11: 
                vlr_ipi_item_sped = '0,00'
                if len(campos) > 29: vlr_ipi_item_sped = campos[29]
                elif len(campos) > 24: vlr_ipi_item_sped = campos[24]
                dados_itens_sped.append({
                    'CHV_NFE': current_chv_nfe, 'N_ITEM_SPED': campos[2], 'COD_PROD_SPED': campos[3], 
                    'CFOP_SPED_ITEM': campos[11], 'CST_ICMS_SPED_ITEM': campos[10] if len(campos) > 10 else '',
                    'VL_OPR_SPED_ITEM': campos[7] if len(campos) > 7 else '0,00',
                    'VL_BC_ICMS_SPED_ITEM': campos[13] if len(campos) > 13 else '0,00',
                    'VL_ICMS_SPED_ITEM': campos[15] if len(campos) > 15 else '0,00',
                    'VL_BC_ICMS_ST_SPED_ITEM': campos[16] if len(campos) > 16 else '0,00',
                    'VL_ICMS_ST_SPED_ITEM': campos[18] if len(campos) > 18 else '0,00',
                    'VLR_IPI_SPED_ITEM': vlr_ipi_item_sped
                })
        
        elif reg_type == 'C190' and current_chv_nfe: # Filho do C100
            # (LEITURA C190 - PARA OS TOTALIZADORES)
            if len(campos) > 11:
                if campos[3]: current_cfops_nfe.add(campos[3]) 
                dados_analiticos_sped.append({
                    'CHV_NFE': current_chv_nfe, 'CST_ICMS_SPED_ITEM': campos[2],
                    'CFOP_SPED_ITEM': campos[3], 'ALIQ_ICMS_SPED_ITEM': campos[4],
                    'VL_OPR_SPED_ITEM': campos[5], 'VL_BC_ICMS_SPED_ITEM': campos[6],
                    'VL_ICMS_SPED_ITEM': campos[7], 'VL_BC_ICMS_ST_SPED_ITEM': campos[8],
                    'VL_ICMS_ST_SPED_ITEM': campos[9], 'VLR_IPI_SPED_ITEM': campos[11]
                })

        # --- Lógica Bloco D (CT-e) ---
        elif reg_type == 'D100':
            # Salva o C100 anterior
            if current_invoice_data:
                current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops_nfe))) if current_cfops_nfe else ''
                dados_completos.append(current_invoice_data)
            
            # Limpa TODOS os estados anteriores (NF-e, CT-e, Energia, Com)
            current_invoice_data = {}; current_cfops_nfe = set(); current_chv_nfe = ''
            current_chv_cte = ''; current_chv_energia = ''; current_chv_comunicacao = ''

            # Pega a Chave do CT-e (Campo 9)
            if len(campos) > 9:
                current_chv_cte = campos[9]
        
        elif reg_type == 'D190' and current_chv_cte: # Filho do D100
            # (LEITURA D190 - PARA ABA BRUTA E TOTALIZADORES)
            if len(campos) > 9:
                # 1. Para Aba Bruta (Dados_CTe_SPED)
                dados_cte_sped_d190.append({
                    'CHV_CTE': current_chv_cte, 'CST_ICMS_SPED_D190': campos[2],
                    'CFOP_SPED_D190': campos[3], 'ALIQ_ICMS_SPED_D190': campos[4],
                    'VL_OPR_SPED_D190': campos[5], 'VL_BC_ICMS_SPED_D190': campos[6],
                    'VL_ICMS_SPED_D190': campos[7], 'VL_RED_BC_SPED_D190': campos[8],
                    'COD_OBS_SPED_D190': campos[9]
                })
                # 2. Para Totalizadores (Unificados)
                dados_analiticos_sped.append({
                    'CHV_NFE': current_chv_cte, # <-- Chave para contagem
                    'CST_ICMS_SPED_ITEM': campos[2], 'CFOP_SPED_ITEM': campos[3],
                    'ALIQ_ICMS_SPED_ITEM': campos[4], 'VL_OPR_SPED_ITEM': campos[5],
                    'VL_BC_ICMS_SPED_ITEM': campos[6], 'VL_ICMS_SPED_ITEM': campos[7],
                    'VL_BC_ICMS_ST_SPED_ITEM': '0,00', 'VL_ICMS_ST_SPED_ITEM': '0,00',
                    'VLR_IPI_SPED_ITEM': '0,00' # CT-e não tem ST/IPI no D190
                })

        # --- Lógica Bloco C (Energia Elétrica) ---
        elif reg_type == 'C500':
            # Salva o C100 anterior
            if current_invoice_data:
                current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops_nfe))) if current_cfops_nfe else ''
                dados_completos.append(current_invoice_data)
            
            # Limpa TODOS os estados anteriores (NF-e, CT-e, Energia, Com)
            current_invoice_data = {}; current_cfops_nfe = set(); current_chv_nfe = ''
            current_chv_cte = ''; current_chv_energia = ''; current_chv_comunicacao = ''

            # Processa C500 (Para aba Conciliacao)
            if len(campos) > 23:
                chv_energia_c500 = campos[10]
                current_chv_energia = chv_energia_c500 if chv_energia_c500 else f"Energia_{campos[6]}_{campos[9]}" # Usa N_DOC e DT_DOC se não tiver chave
                
                dados_completos.append({
                    'CHV_NFE': current_chv_energia, # Chave (ou ID único)
                    'VL_DOC_SPED': campos[12],    # VL_DOC
                    'ICMS_SPED': campos[18],      # VL_ICMS
                    'ICMS_ST_SPED': '0,00', 'IPI_SPED': '0,00', 
                    'PIS_SPED': campos[22], 'COFINS_SPED': campos[23],
                    'FCP_ST_SPED': '0,00', 'IPI_DEVOL_SPED': '0,00', 
                    'ICMS_SN_SPED': '0,00', 'ICMS_MONO_SPED': '0,00',
                    'CFOP_SPED': campos[8], # CFOP Mestre
                    'TIPO_NOTA_SPED': 'Energia Elétrica (C500)' # <-- IDENTIFICADOR
                })

        elif reg_type == 'C590' and current_chv_energia: # Filho do C500
            # (LEITURA C590 - PARA OS TOTALIZADORES)
            if len(campos) > 10:
                dados_analiticos_sped.append({
                    'CHV_NFE': current_chv_energia, # <-- Chave para contagem
                    'CST_ICMS_SPED_ITEM': campos[2], 'CFOP_SPED_ITEM': campos[3],
                    'ALIQ_ICMS_SPED_ITEM': campos[4], 'VL_OPR_SPED_ITEM': campos[5],
                    'VL_BC_ICMS_SPED_ITEM': campos[6], 'VL_ICMS_SPED_ITEM': campos[7],
                    'VL_BC_ICMS_ST_SPED_ITEM': campos[8], 'VL_ICMS_ST_SPED_ITEM': campos[9],
                    'VLR_IPI_SPED_ITEM': '0,00' # Energia não tem IPI
                })
        
        # --- Lógica Bloco D (Comunicação) ---
        elif reg_type == 'D500':
            # Salva o C100 anterior
            if current_invoice_data:
                current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops_nfe))) if current_cfops_nfe else ''
                dados_completos.append(current_invoice_data)
            
            # Limpa TODOS os estados anteriores (NF-e, CT-e, Energia, Com)
            current_invoice_data = {}; current_cfops_nfe = set(); current_chv_nfe = ''
            current_chv_cte = ''; current_chv_energia = ''; current_chv_comunicacao = ''
            
            # Processa D500 (Para aba Conciliacao)
            if len(campos) > 21:
                # D500 não tem chave, usa N_DOC (6) e DT_DOC (9)
                current_chv_comunicacao = f"Comunicação_{campos[6]}_{campos[9]}"
                
                dados_completos.append({
                    'CHV_NFE': current_chv_comunicacao, # ID único
                    'VL_DOC_SPED': campos[11],    # VL_DOC
                    'ICMS_SPED': campos[17],      # VL_ICMS
                    'ICMS_ST_SPED': '0,00', 'IPI_SPED': '0,00', 
                    'PIS_SPED': campos[19], 'COFINS_SPED': campos[21],
                    'FCP_ST_SPED': '0,00', 'IPI_DEVOL_SPED': '0,00', 
                    'ICMS_SN_SPED': '0,00', 'ICMS_MONO_SPED': '0,00',
                    'CFOP_SPED': campos[8], # CFOP Mestre
                    'TIPO_NOTA_SPED': 'Comunicação (D500)' # <-- IDENTIFICADOR
                })

        elif reg_type == 'D590' and current_chv_comunicacao: # Filho do D500
            # (LEITURA D590 - PARA OS TOTALIZADORES)
            if len(campos) > 10:
                dados_analiticos_sped.append({
                    'CHV_NFE': current_chv_comunicacao, # <-- Chave para contagem
                    'CST_ICMS_SPED_ITEM': campos[2], 'CFOP_SPED_ITEM': campos[3],
                    'ALIQ_ICMS_SPED_ITEM': campos[4], 'VL_OPR_SPED_ITEM': campos[5],
                    'VL_BC_ICMS_SPED_ITEM': campos[6], 'VL_ICMS_SPED_ITEM': campos[7],
                    'VL_BC_ICMS_ST_SPED_ITEM': campos[8], 'VL_ICMS_ST_SPED_ITEM': campos[9],
                    'VLR_IPI_SPED_ITEM': '0,00' # Comunicação não tem IPI
                })
                
    # Salva o último C100, C500 ou D500 da lista, se houver
    if current_invoice_data: # (C100)
        current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops_nfe))) if current_cfops_nfe else ''
        dados_completos.append(current_invoice_data)
# --- FIM DA ATUALIZAÇÃO (1/6) ---


# --- ATUALIZADO (2/6): Limpando colunas do D190 ---
def extrair_dados_sped(caminho_arquivo_sped: Path) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Lê o arquivo SPED e extrai dados dos registros C100/C190 (NF-e), D100/D190 (CT-e),
    C500/C590 (Energia) e D500/D590 (Comunicação).
    """
    logging.info('Lendo e processando arquivo SPED (C100, C190, D100, D190, C500, C590, D500, D590)...')
    dados_completos: List[Dict[str, Any]] = []         # C100, C500, D500 (Conciliação)
    dados_itens_sped: List[Dict[str, Any]] = []        # C170 (Itens)
    dados_analiticos_sped: List[Dict[str, Any]] = []     # C190, D190, C590, D590 (Totalizadores)
    dados_cte_sped_d190: List[Dict[str, Any]] = []       # D190 (Aba Bruta CT-e)
    
    encoding_to_try = 'latin-1'

    try:
        with open(caminho_arquivo_sped, 'r', encoding=encoding_to_try) as f:
            _processar_linhas_sped(f, dados_completos, dados_itens_sped, dados_analiticos_sped, dados_cte_sped_d190)
            
    except UnicodeDecodeError:
        logging.warning(f"Falha ao ler SPED com {encoding_to_try}. Tentando utf-8...")
        encoding_to_try = 'utf-8'
        try:
            with open(caminho_arquivo_sped, 'r', encoding=encoding_to_try) as f:
                _processar_linhas_sped(f, dados_completos, dados_itens_sped, dados_analiticos_sped, dados_cte_sped_d190)
        except Exception as e:
            raise Exception(f"Erro inesperado ao ler o arquivo SPED ({encoding_to_try}): {e}")
    except Exception as e:
        raise Exception(f"Erro inesperado ao ler o arquivo SPED ({encoding_to_try}): {e}")

    # Processa C100, C500, D500 (Conciliação)
    if not dados_completos: 
        logging.warning("Nenhum registro C100, C500 ou D500 válido foi encontrado no SPED.")
    
    df_sped = pd.DataFrame(dados_completos)
    if not df_sped.empty:
        # TIPO_NOTA_SPED é string, não deve ser convertido para numérico
        numeric_cols_sped = ['VL_DOC_SPED', 'ICMS_SPED', 'ICMS_ST_SPED', 'IPI_SPED', 'PIS_SPED', 'COFINS_SPED', 'IPI_DEVOL_SPED', 'FCP_ST_SPED', 'ICMS_SN_SPED', 'ICMS_MONO_SPED']
        for col in numeric_cols_sped:
            if col in df_sped.columns: 
                df_sped[col] = pd.to_numeric(df_sped[col].astype(str).str.replace(',', '.'), errors='coerce').fillna(0).round(2)
            else:
                df_sped[col] = 0.0 
            
        # Garante que as colunas de string existam
        string_cols_sped = ['CHV_NFE', 'CFOP_SPED', 'TIPO_NOTA_SPED']
        for col in string_cols_sped:
            if col not in df_sped.columns:
                df_sped[col] = ''

        df_sped = df_sped.fillna('')
        if 'CHV_NFE' in df_sped.columns: df_sped.drop_duplicates(subset=['CHV_NFE'], keep='first', inplace=True)

    # Processa C170 (Itens NF-e)
    df_sped_itens = pd.DataFrame(dados_itens_sped)
    sped_item_cols_c170 = [
        'CHV_NFE', 'N_ITEM_SPED', 'COD_PROD_SPED', 'CFOP_SPED_ITEM', 'CST_ICMS_SPED_ITEM', 
        'VL_OPR_SPED_ITEM', 'VL_BC_ICMS_SPED_ITEM', 'VL_ICMS_SPED_ITEM', 
        'VL_BC_ICMS_ST_SPED_ITEM', 'VL_ICMS_ST_SPED_ITEM', 'VLR_IPI_SPED_ITEM'
    ]
    numeric_sped_item_cols_c170 = [
        'VL_OPR_SPED_ITEM', 'VL_BC_ICMS_SPED_ITEM', 'VL_ICMS_SPED_ITEM', 
        'VL_BC_ICMS_ST_SPED_ITEM', 'VL_ICMS_ST_SPED_ITEM', 'VLR_IPI_SPED_ITEM'
    ]
    if not df_sped_itens.empty:
        df_sped_itens = df_sped_itens.fillna('')
        for col in numeric_sped_item_cols_c170:
             if col in df_sped_itens.columns:
                  df_sped_itens[col] = pd.to_numeric(df_sped_itens[col].astype(str).str.replace(',', '.'), errors='coerce').fillna(0).round(2)
             else:
                  df_sped_itens[col] = 0.0
        if 'CST_ICMS_SPED_ITEM' not in df_sped_itens.columns: df_sped_itens['CST_ICMS_SPED_ITEM'] = ''
        df_sped_itens.drop_duplicates(subset=['CHV_NFE', 'N_ITEM_SPED'], keep='first', inplace=True)
        logging.info(f"Encontrados {len(df_sped_itens)} registros de itens (C170) no SPED.")
    else:
        df_sped_itens = pd.DataFrame(columns=sped_item_cols_c170)
        logging.warning("Nenhum registro de item (C170) foi processado no SPED.")
            
    # Processa C190, D190, C590, D590 (Totalizadores)
    df_sped_analitico_combinado = pd.DataFrame(dados_analiticos_sped)
    numeric_sped_item_cols_combinados = [
        'ALIQ_ICMS_SPED_ITEM', 'VL_OPR_SPED_ITEM', 'VL_BC_ICMS_SPED_ITEM', 'VL_ICMS_SPED_ITEM', 
        'VL_BC_ICMS_ST_SPED_ITEM', 'VL_ICMS_ST_SPED_ITEM', 'VLR_IPI_SPED_ITEM'
    ]
    if not df_sped_analitico_combinado.empty:
        df_sped_analitico_combinado = df_sped_analitico_combinado.fillna('')
        for col in numeric_sped_item_cols_combinados:
             if col in df_sped_analitico_combinado.columns:
                  df_sped_analitico_combinado[col] = pd.to_numeric(df_sped_analitico_combinado[col].astype(str).str.replace(',', '.'), errors='coerce').fillna(0).round(2)
             else:
                  df_sped_analitico_combinado[col] = 0.0
        logging.info(f"Encontrados {len(df_sped_analitico_combinado)} registros analíticos (C190, D190, C590, D590) no SPED.")
    else:
        df_sped_analitico_combinado = pd.DataFrame(columns=numeric_sped_item_cols_combinados + ['CHV_NFE', 'CST_ICMS_SPED_ITEM', 'CFOP_SPED_ITEM'])
        logging.warning("Nenhum registro analítico (C190, D190, C590, D590) foi processado no SPED.")

    # Processa D190 (Aba Bruta CT-e) e remove colunas
    df_sped_cte_d190 = pd.DataFrame(dados_cte_sped_d190)
    sped_item_cols_d190_bruto = [
        'CHV_CTE', 'CST_ICMS_SPED_D190', 'CFOP_SPED_D190', 'ALIQ_ICMS_SPED_D190',
        'VL_OPR_SPED_D190', 'VL_BC_ICMS_SPED_D190', 'VL_ICMS_SPED_D190'
    ]
    numeric_sped_item_cols_d190_bruto = [
        'ALIQ_ICMS_SPED_D190', 'VL_OPR_SPED_D190', 'VL_BC_ICMS_SPED_D190',
        'VL_ICMS_SPED_D190'
    ]
    if not df_sped_cte_d190.empty:
        # Remove as colunas indesejadas que foram lidas
        cols_to_drop_d190 = ['VL_RED_BC_SPED_D190', 'COD_OBS_SPED_D190']
        for col_drop in cols_to_drop_d190:
            if col_drop in df_sped_cte_d190.columns:
                df_sped_cte_d190.drop(columns=[col_drop], inplace=True)
                
        df_sped_cte_d190 = df_sped_cte_d190.fillna('')
        for col in numeric_sped_item_cols_d190_bruto:
             if col in df_sped_cte_d190.columns:
                  df_sped_cte_d190[col] = pd.to_numeric(df_sped_cte_d190[col].astype(str).str.replace(',', '.'), errors='coerce').fillna(0).round(2)
             else:
                  df_sped_cte_d190[col] = 0.0
        logging.info(f"Encontrados e limpos {len(df_sped_cte_d190)} registros analíticos (D190) de CT-e no SPED.")
    else:
        df_sped_cte_d190 = pd.DataFrame(columns=sped_item_cols_d190_bruto)
        logging.warning("Nenhum registro analítico (D190) de CT-e foi processado no SPED.")

    return df_sped, df_sped_itens, df_sped_analitico_combinado, df_sped_cte_d190
# --- FIM DA ATUALIZAÇÃO (2/6) ---


# --- O RESTANTE DO CÓDIGO (XML, REGRAS, ETC.) PERMANECE IGUAL ---
def processar_pasta_xml(pasta_xmls: Path, window: sg.Window) -> pd.DataFrame:
    # (Esta função permanece inalterada, continua lendo XML para a conciliação)
    logging.info('Lendo arquivos XML...')
    dados_totais: List[Dict[str, Any]] = []
    dados_itens: List[Dict[str, Any]] = []
    ns = {'nfe': 'http://www.portalfiscal.inf.br/nfe'}

    def get_text(element: Optional[ET.Element], path: str, default: str = '') -> str:
        if element is None: return default
        node = element.find(path, ns)
        return node.text.strip() if node is not None and node.text is not None else default 

    def get_float(element: Optional[ET.Element], path: str, default: float = 0.0) -> float:
        text_val = get_text(element, path, '') 
        if not text_val: return default
        try:
            return float(text_val.replace(',', '.')) 
        except (ValueError, TypeError):
            return default

    try:
        lista_arquivos_xml = list(pasta_xmls.glob('*.xml')) + list(pasta_xmls.glob('*.XML'))
    except FileNotFoundError: raise Exception(f"A pasta de XMLs não foi encontrada: {pasta_xmls}")
    
    total_files = len(lista_arquivos_xml)
    logging.info(f"Encontrados {total_files} arquivos .xml/.XML para processar.")
    window.write_event_value('-PROGRESS_UPDATE-', (0, total_files))
    if not lista_arquivos_xml: raise Exception(f"Nenhum arquivo .xml ou .XML encontrado na pasta '{pasta_xmls}'.")

    chaves_processadas: set[str] = set()
    arquivos_com_erro = 0

    for i, arquivo in enumerate(lista_arquivos_xml):
        try:
            tree = ET.parse(str(arquivo))
            root = tree.getroot()
            
            # --- Tenta identificar CT-e (e pula) ---
            if root.tag.endswith('cteProc') or root.tag.endswith('CteProc'):
                logging.info(f"Ignorando arquivo CT-e: {arquivo.name}")
                window.write_event_value('-PROGRESS_UPDATE-', (i + 1, total_files))
                continue
            # --- Fim da verificação de CT-e ---
            
            inf_nfe = root.find('.//nfe:infNFe', ns)
            if inf_nfe is None:
                logging.warning(f"Tag <infNFe> não encontrada: {arquivo.name}. Pulando.")
                arquivos_com_erro += 1
                continue
            
            chave_nfe = inf_nfe.attrib.get('Id', '').replace('NFe', '')
            if not chave_nfe or len(chave_nfe) != 44:
                logging.warning(f"Chave NFe inválida/ausente no XML: {arquivo.name}. Chave='{chave_nfe}'. Pulando.")
                arquivos_com_erro += 1
                continue

            if chave_nfe in chaves_processadas:
                logging.warning(f"XML DUPLICADO (mesma chave): {arquivo.name}. Pulando.")
                window.write_event_value('-PROGRESS_UPDATE-', (i + 1, total_files)) 
                continue
            chaves_processadas.add(chave_nfe)
            
            ide = inf_nfe.find('nfe:ide', ns)
            emit = inf_nfe.find('nfe:emit', ns)
            dest = inf_nfe.find('nfe:dest', ns)
            
            numero_nf = get_text(ide, 'nfe:nNF')
            
            fin_nfe_code = get_text(ide, 'nfe:finNFe', default='1')
            tipo_nota_texto = MAPA_FINNFE.get(fin_nfe_code, 'Desconhecido') 
            
            cnpj_emitente = get_text(emit, 'nfe:CNPJ', default=get_text(emit, 'nfe:CPF'))
            
            cnpj_dest = get_text(dest, 'nfe:CNPJ')
            cpf_dest = get_text(dest, 'nfe:CPF')
            
            tipo_dest = 'OUTRO'
            if cnpj_dest and cnpj_dest.isdigit() and len(cnpj_dest) >= 14:
                tipo_dest = 'PJ'
            elif cpf_dest and cpf_dest.isdigit() and len(cpf_dest) >= 11:
                tipo_dest = 'PF'
            
            icms_tot_element = root.find('.//nfe:ICMSTot', ns)
            dados_impostos: Dict[str, float] = {
                'VL_DOC_XML': round(get_float(icms_tot_element, 'nfe:vNF'), 2),
                'ICMS_XML': round(get_float(icms_tot_element, 'nfe:vICMS'), 2),
                'ICMS_ST_XML': round(get_float(icms_tot_element, 'nfe:vST'), 2),
                'IPI_XML': round(get_float(icms_tot_element, 'nfe:vIPI'), 2),
                'IPI_DEVOL_XML': round(get_float(icms_tot_element, 'nfe:vIPIDevol'), 2),
                'FCP_ST_XML': round(get_float(icms_tot_element, 'nfe:vFCPST'), 2),
                'ICMS_SN_XML': 0.0,
                'ICMS_MONO_XML': 0.0
            }
                
            cfops_set: set[str] = set()
            cest_set: set[str] = set()
            icms_sn_total_itens: float = 0.0
            icms_mono_total_itens: float = 0.0
            
            itens_list = root.findall('.//nfe:det', ns)
            if not itens_list:
                logging.warning(f"Nenhum item (<det>) encontrado no XML: {chave_nfe}. Pulando itens.")

            for item in itens_list:
                prod = item.find('nfe:prod', ns)
                imposto = item.find('nfe:imposto', ns)
                if prod is None or imposto is None: continue 

                cfop_text = get_text(prod, 'nfe:CFOP'); cfops_set.add(cfop_text)
                cest_code = get_text(prod, 'nfe:CEST'); cest_set.add(cest_code)
                
                cst_icms_xml = ''; vlr_bc_icms_xml = 0.0; p_icms_xml = 0.0
                vlr_icms_sn_item = 0.0
                
                icms_element = imposto.find('nfe:ICMS', ns)
                if icms_element is not None:
                    icms_type_tag = next(iter(icms_element), None) 
                    if icms_type_tag is not None:
                        cst_icms_xml = get_text(icms_type_tag, 'nfe:CST', default=get_text(icms_type_tag, 'nfe:CSOSN'))
                        vlr_bc_icms_xml = get_float(icms_type_tag, 'nfe:vBC') 
                        p_icms_xml_raw = get_float(icms_type_tag, 'nfe:pICMS')
                        if p_icms_xml_raw > 0: p_icms_xml = round(p_icms_xml_raw / 100.0, 4)
                        vlr_icms_sn_item = get_float(icms_type_tag, 'nfe:vCredICMSSN')
                
                icms_sn_total_itens += vlr_icms_sn_item
                
                vlr_icms_mono_item = 0.0
                vlr_icms_mono_item += get_float(imposto.find('.//nfe:vICMSMono', ns), '.')
                vlr_icms_mono_item += get_float(imposto.find('.//nfe:vICMSMonoOp', ns), '.')
                vlr_icms_mono_item += get_float(imposto.find('.//nfe:vICMSMonoDifer', ns), '.')
                vlr_icms_mono_item += get_float(imposto.find('.//nfe:vICMSMonoRet', ns), '.')
                icms_mono_total_itens += vlr_icms_mono_item
                        
                vlr_unit_base = get_float(prod, 'nfe:vUnCom'); quantidade = get_float(prod, 'nfe:qCom'); vlr_frete_item = get_float(prod, 'nfe:vFrete'); vlr_seguro_item = get_float(prod, 'nfe:vSeg'); vlr_desconto_item = get_float(prod, 'nfe:vDesc'); vlr_outras_desp = get_float(prod, 'nfe:vOutro')
                vlr_icms_item = get_float(imposto.find('.//nfe:vICMS', ns), '.'); vlr_icms_st_item = get_float(imposto.find('.//nfe:vICMSST', ns), '.'); vlr_fcp_st_item = get_float(imposto.find('.//nfe:vFCPST', ns), '.'); vlr_pis_item = get_float(imposto.find('.//nfe:vPIS', ns), '.'); vlr_cofins_item = get_float(imposto.find('.//nfe:vCOFINS', ns), '.')
                
                vlr_ipi_item = get_float(imposto.find('.//nfe:vIPI', ns), '.')
                imposto_devol = item.find('nfe:impostoDevol', ns) 
                vlr_ipi_devolvido_item = 0.0
                if imposto_devol is not None:
                    vlr_ipi_devolvido_item = get_float(imposto_devol, 'nfe:IPI/nfe:vIPIDevol')
                vlr_ipi_item = vlr_ipi_item + vlr_ipi_devolvido_item
                
                vlr_prod_base = get_float(prod, 'nfe:vProd')

                vlr_prod_calculado = round(vlr_prod_base + vlr_ipi_item + vlr_icms_st_item + vlr_fcp_st_item + vlr_frete_item + vlr_seguro_item - vlr_desconto_item + vlr_outras_desp, 2)
                
                icms_a_deduzir = 0.0
                if vlr_icms_mono_item == 0.0:
                    icms_a_deduzir = round(vlr_icms_item, 2) + round(vlr_icms_sn_item, 2)
                
                bc_pis_cofins_item = round(
                    vlr_prod_calculado - 
                    icms_a_deduzir - 
                    round(vlr_icms_st_item, 2) - 
                    round(vlr_fcp_st_item, 2) - 
                    round(vlr_ipi_item, 2), 
                2)

                item_data: Dict[str, Any] = {
                    'CHV_NFE': chave_nfe, 'CNPJ_EMITENTE': cnpj_emitente, 'N_ITEM': item.attrib.get('nItem', ''), 
                    'TIPO_NOTA': tipo_nota_texto,
                    'TIPO_DESTINATARIO': tipo_dest,
                    'COD_PROD': get_text(prod, 'nfe:cProd'), 'DESC_PROD': get_text(prod, 'nfe:xProd'), 
                    'NCM': get_text(prod, 'nfe:NCM'), 
                    'CEST': cest_code,
                    'cBenef': get_text(prod, 'nfe:cBenef'), 
                    'CFOP': cfop_text, 
                    'QTD': quantidade, 
                    'UNID': get_text(prod, 'nfe:uCom'), 
                    'VLR_UNIT': vlr_unit_base, 
                    'VLR_PROD': vlr_prod_calculado, 
                    'DESPESA_XML': round(vlr_outras_desp, 2),
                    'VLR_ICMS': round(vlr_icms_item, 2), 
                    'VLR_ICMS_ST': round(vlr_icms_st_item, 2), 
                    'VLR_FCP_ST': round(vlr_fcp_st_item, 2), 
                    'VLR_IPI': round(vlr_ipi_item, 2), 
                    'VLR_PIS': round(vlr_pis_item, 2), 
                    'VLR_COFINS': round(vlr_cofins_item, 2), 
                    'VLR_ICMS_SN': round(vlr_icms_sn_item, 2),
                    'VLR_ICMS_MONO': round(vlr_icms_mono_item, 2), 
                    'BC_PIS_COFINS_CALC': bc_pis_cofins_item if bc_pis_cofins_item > 0 else 0.0, 
                    'VLR_TOTAL_NF': dados_impostos['VL_DOC_XML'],
                    'CST_ICMS_XML': cst_icms_xml, 
                    'VLR_BC_ICMS_XML': round(vlr_bc_icms_xml, 2),
                    'pICMS_XML': p_icms_xml
                }
                dados_itens.append(item_data)
                
            dados_impostos['ICMS_SN_XML'] = round(icms_sn_total_itens, 2)
            dados_impostos['ICMS_MONO_XML'] = round(icms_mono_total_itens, 2)

            linha_completa: Dict[str, Any] = {
                'CHV_NFE': chave_nfe, 
                'NUM_NF': numero_nf,
                'CNPJ_EMITENTE': cnpj_emitente,
                'CFOP_XML': '/'.join(sorted(list(filter(None, cfops_set)))) if cfops_set else '',
                'CEST_XML': '/'.join(sorted(list(filter(None, cest_set)))) if cest_set else '',
                'TIPO_NOTA': tipo_nota_texto
            }
            linha_completa.update(dados_impostos)
            dados_totais.append(linha_completa)
            
        except ET.ParseError: 
            logging.warning(f"Ignorando XML mal formatado: {arquivo.name}"); 
            window.write_event_value('-XML_PARSE_ERROR-', arquivo.name); 
            arquivos_com_erro += 1
            continue
        except Exception as e: 
            logging.error(f"Erro inesperado ao processar o XML {arquivo.name}: {e}"); 
            arquivos_com_erro += 1
            continue
        
        window.write_event_value('-PROGRESS_UPDATE-', (i + 1, total_files))

    if not dados_totais: 
        logging.warning("Nenhum XML de NF-e válido foi processado.")
    
    if arquivos_com_erro > 0:
        logging.warning(f"{arquivos_com_erro} de {total_files} arquivos XML não puderam ser processados (erros ou CT-es).")

    logging.info("Processamento de XMLs (NF-e) concluído.")
    df_totais = pd.DataFrame(dados_totais)
    df_itens = pd.DataFrame(dados_itens) 

    if not df_totais.empty:
        df_totais.drop_duplicates(subset=['CHV_NFE'], keep='first', inplace=True)
    if not df_itens.empty:
        df_itens.drop_duplicates(subset=['CHV_NFE', 'N_ITEM'], keep='first', inplace=True)
    
    global df_itens_global
    df_itens_global = df_itens 
    
    return df_totais 


def ler_regras_acumuladores(caminho_regras: Path) -> pd.DataFrame:
    # (Esta função permanece inalterada)
    logging.info('Lendo arquivo de regras de acumuladores...')
    try:
        dtype_map = {'CNPJ_CPF': str, 'CFOP': str, 'ACUMULADOR': str}
        suffix = caminho_regras.suffix.lower()
        if suffix == '.csv':
            try:
                df = pd.read_csv(caminho_regras, dtype=dtype_map, sep=None, engine='python', encoding='utf-8-sig')
                if len(df.columns) < 3: raise ValueError("Poucas colunas detectadas.")
            except Exception:
                logging.warning("Detecção automática falhou. Tentando ',' e utf-8...")
                try:
                    df = pd.read_csv(caminho_regras, dtype=dtype_map, sep=',', encoding='utf-8-sig')
                except Exception:
                    logging.warning("Falha com ','. Tentando ';' e latin-1...")
                    df = pd.read_csv(caminho_regras, dtype=dtype_map, sep=';', encoding='latin-1')
        elif suffix in ['.xlsx', '.xls']:
            try: df = pd.read_excel(caminho_regras, sheet_name='CNPJ/CFOP (SPED)', dtype=dtype_map)
            except Exception: logging.warning("'CNPJ/CFOP (SPED)' sheet not found. Reading the first sheet."); df = pd.read_excel(caminho_regras, dtype=dtype_map)
        else: raise ValueError("Formato de arquivo de regras não suportado. Use .csv ou .xlsx/.xls")

        required_cols = ['CNPJ_CPF', 'CFOP', 'ACUMULADOR']
        df.columns = df.columns.str.strip()
        missing_cols = [col for col in required_cols if col not in df.columns]
        if missing_cols: raise ValueError(f"O arquivo de regras não contém as colunas obrigatórias: {', '.join(missing_cols)}. Colunas encontradas: {df.columns.tolist()}")
        
        for col in required_cols: df[col] = df[col].astype(str).str.strip()
        
        def _normalize_cnpj_cpf(text: str) -> str:
            if not isinstance(text, str): return ''
            return ''.join(filter(str.isdigit, text))
        df['CNPJ_CPF'] = df['CNPJ_CPF'].apply(_normalize_cnpj_cpf)
            
        df.dropna(subset=required_cols, inplace=True)
        
        df['ACUMULADOR'] = df['ACUMULADOR'].apply(
            lambda x: str(int(float(x))) if isinstance(x, str) and x.replace('.', '', 1).isdigit() and float(x) == int(float(x)) else str(x)
        )
        df['ACUMULADOR'] = df['ACUMULADOR'].str.replace(r'\.0$', '', regex=True)

        duplicates = df.duplicated(subset=['CNPJ_CPF', 'CFOP'], keep=False)
        if duplicates.any():
            logging.warning("Regras duplicadas (mesmo CNPJ_CPF e CFOP) encontradas. Marcando como 'REVISAR'.")
            df.loc[duplicates, 'ACUMULADOR'] = 'REVISAR'
        df.drop_duplicates(subset=['CNPJ_CPF', 'CFOP'], keep='first', inplace=True)
        
        logging.info(f"Encontradas {len(df)} regras de acumuladores únicas.")
        return df
    except FileNotFoundError: raise Exception(f"Arquivo de regras não encontrado em: {caminho_regras}")
    except ImportError: sg.popup_error("A biblioteca 'openpyxl' (para .xlsx) ou 'xlrd' (para .xls) é necessária.\n\nInstale com:\npip install openpyxl xlrd", title="Dependência Faltando"); raise
    except Exception as e: logging.error(f"Erro ao processar o arquivo de regras: {e}"); raise

def get_acumulador(row: pd.Series, regras_map: Dict[Tuple[str, str], str]) -> str:
    # (Esta função permanece inalterada)
    cnpj_raw = row.get('CNPJ_EMITENTE', '')
    if not cnpj_raw or pd.isna(cnpj_raw): return ''
    cnpj = ''.join(filter(str.isdigit, str(cnpj_raw)))
    if not cnpj: return ''
    # Usa CFOP_SPED (C100, C500, D500) ou CFOP_XML (NF-e)
    cfops_str = str(row.get('CFOP_SPED', '')) if pd.notna(row.get('CFOP_SPED')) and row.get('CFOP_SPED') else str(row.get('CFOP_XML', ''))
    cfops = set(filter(None, cfops_str.split('/')))
    if not cfops: return ''
    found_acumuladores: set[str] = set()
    for cfop in cfops:
        acumulador = regras_map.get((cnpj, str(cfop))) 
        if acumulador: found_acumuladores.add(acumulador)
    if not found_acumuladores: return ''
    elif 'REVISAR' in found_acumuladores: return 'REVISAR'
    elif len(found_acumuladores) > 1:
        logging.warning(f"Múltiplos acumuladores ({found_acumuladores}) para CNPJ {cnpj}, CFOPs {cfops} na nota {row.get('CHV_NFE', '')}. Marcado REVISAR.")
        return 'REVISAR'
    else: return found_acumuladores.pop()

def check_cfop_status(row: pd.Series) -> str:
    # (Esta função permanece inalterada)
    xml_cfops_str, sped_cfops_str = str(row.get('CFOP_XML', '')), str(row.get('CFOP_SPED', ''))
    
    # Se for C500/D500, não tem XML, então o status é N/A
    if not xml_cfops_str and sped_cfops_str:
        return 'N/A' # É um C500 ou D500
        
    xml_cfops = set(filter(None, xml_cfops_str.split('/')))
    sped_cfops = set(filter(None, sped_cfops_str.split('/')))
    if not xml_cfops and not sped_cfops: return 'N/A'
    if not xml_cfops or not sped_cfops: return 'DIVERGENTE'
    if len(xml_cfops) == 1 and len(sped_cfops) == 1:
        xml_cfop = list(xml_cfops)[0]; sped_cfop = list(sped_cfops)[0]
        expected_sped_cfop = xml_cfop
        if xml_cfop.startswith('5'): expected_sped_cfop = '1' + xml_cfop[1:]
        elif xml_cfop.startswith('6'): expected_sped_cfop = '2' + xml_cfop[1:]
        elif xml_cfop.startswith('7'): expected_sped_cfop = '3' + xml_cfop[1:]
        return 'OK' if sped_cfop == expected_sped_cfop else 'DIVERGENTE'
    expected_sped_equivalents = set()
    for cfop in xml_cfops:
        if cfop.startswith('5'): expected_sped_equivalents.add('1' + cfop[1:])
        elif cfop.startswith('6'): expected_sped_equivalents.add('2' + cfop[1:])
        elif cfop.startswith('7'): expected_sped_equivalents.add('3' + cfop[1:])
        else: expected_sped_equivalents.add(cfop)
    if sped_cfops == expected_sped_equivalents: return 'OK (Múltiplos)'
    else: return 'REVISAR (Múltiplos)'


def calcular_status_geral(row: pd.Series) -> str:
    # (Esta função permanece inalterada)
    if row['SITUACAO_NOTA'] in ['FALTA XML', 'FALTA NO SPED']: return row['SITUACAO_NOTA']
    status_cols = [col for col in row.index if col.startswith('STATUS_')]
    all_status_values = row[status_cols].values
    if 'DIVERGENTE' in all_status_values: return 'DIVERGENTE'
    if 'REVISAR' in all_status_values or 'REVISAR (Múltiplos)' in all_status_values or row['SITUACAO_NOTA'] == 'SEM CNPJ NO XML': return 'REVISAR'
    return 'OK'


def _executar_analise_detalhada_interna(df_itens_xml: pd.DataFrame, arquivo_excel_regras: Path) -> pd.DataFrame:
    # (Esta função permanece inalterada)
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


# --- FUNÇÃO DE TOTALIZAÇÃO (POR CFOP + CST) ---
# --- ATUALIZADO (3/6): Aceita dados combinados (C190, D190, C590, D590) ---
# --- ★ MODIFICADO CONFORME SOLICITAÇÃO ★ ---
# --- FUNÇÃO DE TOTALIZAÇÃO (POR CFOP + CST) ---
# --- ATUALIZADO (3/6): Aceita dados combinados (C190, D190, C590, D590) ---
# --- ★ MODIFICADO CONFORME SOLICITAÇÃO (V2 - SEPARAÇÃO POR ALÍQUOTA) ★ ---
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

# --- ATUALIZADO (4/6): Adicionando df_cte_bruto_aba e formatação da nova coluna ★ V2 ★ ---
def gerar_relatorio_excel(
    caminho_saida: Path,
    df_recon_relatorio: pd.DataFrame,
    df_itens_aba: pd.DataFrame,
    df_aliquota_aba: pd.DataFrame,
    df_totalizadores_entrada: pd.DataFrame, 
    df_totalizadores_saida: pd.DataFrame,
    df_cte_bruto_aba: pd.DataFrame # <-- (D190 Bruto)
) -> None:
    """Gera o arquivo Excel final com todas as abas e formatações."""
    
    writer = None
    try:
        writer = pd.ExcelWriter(str(caminho_saida), engine='openpyxl')
    except ImportError:
        sg.popup_error("'openpyxl' é necessário. Instale com: pip install openpyxl"); raise

    # --- Definição dos Estilos (Sintaxe OpenPyXL) ---
    header_fill = PatternFill(start_color='2D3E50', end_color='2D3E50', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    ok_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    ok_font = Font(color='006100')
    divergent_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    divergent_font = Font(color='9C0006')
    revisar_fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
    revisar_font = Font(color='9C6500')
    multiple_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    multiple_font = Font(bold=True)
    na_font = Font(color='808080', italic=True)

    format_currency = 'R$ #,##0.00'
    format_percent = '0.00%'
    format_number = '#,##0.0000'
    format_mva = '0.00'
    format_aliquota = '0.00' 

    # --- ATUALIZADO (5/6): Função auxiliar para aplicar estilos e regras (com C500/D500) ---
    def apply_styles_and_rules_v2(ws: Worksheet, df: pd.DataFrame, status_cols_map: Dict, cfop_cols_map: Dict, col_formats_map: Dict):
        """Aplica cabeçalho, larguras, formatos e formatação condicional."""
        if df.empty: return
        
        max_row = ws.max_row
        max_col = ws.max_column

        # Aplicar formato de cabeçalho
        for cell in ws[1]: 
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align
            cell.border = thin_border

        # Aplicar formatação condicional (Regras de Status)
        for col_name, col_idx in status_cols_map.items():
            col_letter = get_column_letter(col_idx + 1)
            cell_range = f"{col_letter}2:{col_letter}{max_row}"
            first_cell = f"{col_letter}2"

            if col_name == 'TIPO_NOTA':
                # Regras de NF-e
                ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"Devolução"'], stopIfTrue=True, fill=divergent_fill, font=divergent_font))
                ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"Complementar"'], stopIfTrue=True, fill=revisar_fill, font=revisar_font))
                ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"Ajuste"'], stopIfTrue=True, fill=revisar_fill, font=revisar_font))
                # Regras de C500 / D500 (NOVO)
                ws.conditional_formatting.add(cell_range, FormulaRule(formula=[f'ISNUMBER(SEARCH("Energia Elétrica",{first_cell}))'], stopIfTrue=True, fill=revisar_fill, font=revisar_font))
                ws.conditional_formatting.add(cell_range, FormulaRule(formula=[f'ISNUMBER(SEARCH("Comunicação",{first_cell}))'], stopIfTrue=True, fill=revisar_fill, font=revisar_font))

            # Regras de Status (Divergente, Falta, Revisar, OK)
            ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"DIVERGENTE"'], stopIfTrue=True, fill=divergent_fill, font=divergent_font))
            ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"FALTA XML"'], stopIfTrue=True, fill=divergent_fill, font=divergent_font))
            ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"FALTA NO SPED"'], stopIfTrue=True, fill=divergent_fill, font=divergent_font))
            
            ws.conditional_formatting.add(cell_range, FormulaRule(formula=[f'ISNUMBER(SEARCH("REVISAR",{first_cell}))'], stopIfTrue=True, fill=revisar_fill, font=revisar_font))
            ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"SEM CNPJ NO XML"'], stopIfTrue=True, fill=revisar_fill, font=revisar_font))

            ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"OK"'], stopIfTrue=True, fill=ok_fill, font=ok_font))
            
            ws.conditional_formatting.add(cell_range, CellIsRule(operator='equal', formula=['"N/A"'], stopIfTrue=True, font=na_font))

        # Regras de CFOP
        for col_name, col_idx in cfop_cols_map.items():
            col_letter = get_column_letter(col_idx + 1)
            cell_range = f"{col_letter}2:{col_letter}{max_row}"
            first_cell = f"{col_letter}2"
            ws.conditional_formatting.add(cell_range, FormulaRule(formula=[f'ISNUMBER(SEARCH("/",{first_cell}))'], stopIfTrue=True, fill=multiple_fill, font=multiple_font))
            if col_name == 'STATUS_CFOP':
                ws.conditional_formatting.add(cell_range, FormulaRule(formula=[f'ISNUMBER(SEARCH("Múltiplos",{first_cell}))'], stopIfTrue=True, fill=multiple_fill, font=multiple_font))

        # Aplicar larguras de coluna e formatos de número
        for col_idx_0based, (col_name, width, num_format) in col_formats_map.items():
            col_letter = get_column_letter(col_idx_0based + 1)
            ws.column_dimensions[col_letter].width = width
            
            if num_format and max_row > 1:
                for row_idx in range(2, max_row + 1):
                    ws.cell(row=row_idx, column=col_idx_0based + 1).number_format = num_format
                            
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
    # --- FIM DA ATUALIZAÇÃO (5/6) ---

    try:
        # --- GERAÇÃO DA ABA 'Conciliacao' ---
        if not df_recon_relatorio.empty:
            df_recon_relatorio.to_excel(writer, sheet_name='Conciliacao', index=False)
            ws_conciliacao = writer.sheets['Conciliacao']
            
            status_cols_conc = {}
            cfop_cols_conc = {}
            col_formats_conc = {}
            
            for col_idx, col_name in enumerate(df_recon_relatorio.columns):
                num_format_to_apply = None
                width = 18
                
                if col_name.startswith('STATUS_') or col_name == 'SITUACAO_NOTA':
                    status_cols_conc[col_name] = col_idx
                
                if col_name in ['CFOP_XML', 'CFOP_SPED', 'STATUS_CFOP']:
                    cfop_cols_conc[col_name] = col_idx
                
                if any(substring in col_name for substring in ['VL_', 'ICMS', 'IPI', 'PIS', 'COFINS', 'FCP', 'BC_']):
                    num_format_to_apply = format_currency
                elif col_name == 'CHV_NFE': width = 48
                elif col_name == 'CEST_XML': width = 25
                elif col_name == 'TIPO_NOTA': 
                    width = 25 # Aumentado para "Energia Elétrica (C500)"
                    status_cols_conc[col_name] = col_idx 
                else:
                    try: max_len = max(len(str(col_name)), df_recon_relatorio[col_name].astype(str).map(len).max(), 8) + 2
                    except: max_len = len(str(col_name)) + 5
                    width = min(max_len, 60)
                
                col_formats_conc[col_idx] = (col_name, width, num_format_to_apply)
            
            apply_styles_and_rules_v2(ws_conciliacao, df_recon_relatorio, status_cols_conc, cfop_cols_conc, col_formats_conc)
        else:
            logging.warning("DataFrame de conciliação (NF-e, C500, D500) vazio. Aba 'Conciliacao' não será gerada (ou estará vazia).")

        # --- GERAÇÃO DA ABA 'Itens_XML' ---
        if not df_itens_aba.empty:
            logging.info("Gerando aba 'Itens_XML' (motor openpyxl)...")
            df_itens_aba.to_excel(writer, sheet_name='Itens_XML', index=False)
            ws_itens = writer.sheets['Itens_XML']
            
            status_cols_itens = {}
            cfop_cols_itens = {}
            col_formats_itens = {}

            for col_idx, col_name in enumerate(df_itens_aba.columns):
                num_format_to_apply = None
                width = 18
                
                if col_name.startswith('STATUS_') or col_name == 'SITUACAO_NOTA':
                    status_cols_itens[col_name] = col_idx
                
                sped_item_currency_cols = ['VL_OPR_SPED_ITEM', 'VL_BC_ICMS_SPED_ITEM', 'VL_ICMS_SPED_ITEM', 'VL_BC_ICMS_ST_SPED_ITEM', 'VL_ICMS_ST_SPED_ITEM', 'VLR_IPI_SPED_ITEM']
                
                if (any(substring in col_name for substring in ['VL_', '_SPED', '_CALC', '_XML', 'VLR_', 'DIF_', 'IPI_SPED (Item C170)']) or col_name in sped_item_currency_cols) \
                    and col_name not in ['CFOP_XML', 'CFOP_SPED', 'CFOP_SPED_ITEM', 'CST_ICMS_XML', 'VLR_UNIT', 'CST_ICMS_SPED_ITEM']:
                    num_format_to_apply = format_currency
                    width = 16
                elif col_name == 'pICMS_XML': 
                    num_format_to_apply = format_percent
                    width = 10
                elif col_name == 'MVA ORIGINAL': 
                    num_format_to_apply = format_mva
                    width = 12
                elif col_name == 'QTD' or col_name == 'VLR_UNIT': 
                    num_format_to_apply = format_number
                    width = 14
                elif col_name == 'CHV_NFE': width = 48
                elif col_name == 'CEST': width = 25
                elif col_name == 'TIPO_NOTA': 
                    width = 25
                    status_cols_itens[col_name] = col_idx
                elif col_name == 'TIPO_DESTINATARIO': width = 10
                else:
                    try: max_len = max(len(str(col_name)), df_itens_aba[col_name].astype(str).map(len).max(), 8) + 2
                    except: max_len = len(str(col_name)) + 5
                    width = min(max_len, 40)
                    
                col_formats_itens[col_idx] = (col_name, width, num_format_to_apply)
            
            apply_styles_and_rules_v2(ws_itens, df_itens_aba, status_cols_itens, cfop_cols_itens, col_formats_itens)
        else:
            logging.warning("DataFrame de itens vazio. Aba 'Itens_XML' não será gerada.")

        # --- GERAÇÃO DA ABA 'Aliquota_XML' ---
        if not df_aliquota_aba.empty:
            logging.info("Gerando aba 'Aliquota_XML' (motor openpyxl)...")
            df_aliquota_aba.to_excel(writer, sheet_name='Aliquota_XML', index=False)
            ws_aliquota = writer.sheets['Aliquota_XML']
            
            col_formats_aliquota = {}
            for col_idx, col_name in enumerate(df_aliquota_aba.columns):
                num_format_to_apply = None
                width = 18
                
                if col_name == 'Aliquota ICMS (XML)':
                    num_format_to_apply = format_percent
                elif col_name == 'MVA Original (Regra)':
                    num_format_to_apply = format_mva
                    width = 15
                elif col_name in ['VLR_BC_ICMS_XML', 'VLR_ICMS', 'VLR_ICMS_ST', 'VLR_PROD', 'VLR_TOTAL_NF', 'VLR_ICMS_SOMA_SN']:
                    num_format_to_apply = format_currency
                elif col_name == 'CEST': width = 25
                elif col_name == 'TIPO_NOTA': width = 25
                else:
                    try: max_len = max(len(str(col_name)), df_aliquota_aba[col_name].astype(str).map(len).max(), 8) + 2
                    except: max_len = len(str(col_name)) + 5
                    width = min(max_len, 40)
                    
                col_formats_aliquota[col_idx] = (col_name, width, num_format_to_apply)
            
            apply_styles_and_rules_v2(ws_aliquota, df_aliquota_aba, {}, {}, col_formats_aliquota)
            
        # --- GERAÇÃO DA ABA 'Totalizadores_Entrada' ---
        if not df_totalizadores_entrada.empty:
            logging.info("Gerando aba 'Totalizadores_Entrada' (motor openpyxl)...")
            df_totalizadores_entrada.to_excel(writer, sheet_name='Totalizadores_Entrada', index=False)
            ws_totalizadores_ent = writer.sheets['Totalizadores_Entrada']

            col_formats_ent = {}
            for col_idx, col_name in enumerate(df_totalizadores_entrada.columns):
                num_format_to_apply = None
                width = 18
                
                if col_name in ['Total Operação', 'Base de Cálculo ICMS', 'Total ICMS', 'Base de Cálculo ICMS ST', 'Total ICMS ST', 'Total IPI']:
                    num_format_to_apply = format_currency
                    width = 19
                elif col_name == 'Alíquota ICMS':
                    num_format_to_apply = format_aliquota 
                    width = 12
                # --- ★ FORMATAÇÃO ATUALIZADA (V2) ★ ---
                elif col_name == 'Alíquota (SPED)':
                    num_format_to_apply = format_aliquota # Formato numérico
                    width = 15 
                # --- ★ FIM DA ATUALIZAÇÃO ★ ---
                elif col_name == 'CFOP (SPED)': width = 12
                elif col_name == 'CST (SPED)': width = 10
                elif col_name == 'Descricao CST':
                    num_format_to_apply = None
                    width = 45 # Coluna larga para a descrição
                elif col_name == 'QTD Documentos': width = 10
                
                col_formats_ent[col_idx] = (col_name, width, num_format_to_apply)
            
            apply_styles_and_rules_v2(ws_totalizadores_ent, df_totalizadores_entrada, {}, {}, col_formats_ent)
        else:
            logging.warning("DataFrame de totalizadores (Entrada) vazio. Aba 'Totalizadores_Entrada' não será gerada.")

        # --- GERAÇÃO DA ABA 'Totalizadores_Saida' ---
        if not df_totalizadores_saida.empty:
            logging.info("Gerando aba 'Totalizadores_Saida' (motor openpyxl)...")
            df_totalizadores_saida.to_excel(writer, sheet_name='Totalizadores_Saida', index=False)
            ws_totalizadores_sai = writer.sheets['Totalizadores_Saida']

            col_formats_sai = {}
            for col_idx, col_name in enumerate(df_totalizadores_saida.columns):
                num_format_to_apply = None
                width = 18
                
                if col_name in ['Total Operação', 'Base de Cálculo ICMS', 'Total ICMS', 'Base de Cálculo ICMS ST', 'Total ICMS ST', 'Total IPI']:
                    num_format_to_apply = format_currency
                    width = 19
                elif col_name == 'Alíquota ICMS':
                    num_format_to_apply = format_aliquota 
                    width = 12
                # --- ★ FORMATAÇÃO ATUALIZADA (V2) ★ ---
                elif col_name == 'Alíquota (SPED)':
                    num_format_to_apply = format_aliquota # Formato numérico
                    width = 15
                # --- ★ FIM DA ATUALIZAÇÃO ★ ---
                elif col_name == 'CFOP (SPED)': width = 12
                elif col_name == 'CST (SPED)': width = 10
                elif col_name == 'Descricao CST':
                    num_format_to_apply = None
                    width = 45 # Coluna larga para a descrição
                elif col_name == 'QTD Documentos': width = 10
                
                col_formats_sai[col_idx] = (col_name, width, num_format_to_apply)
            
            apply_styles_and_rules_v2(ws_totalizadores_sai, df_totalizadores_saida, {}, {}, col_formats_sai)
        else:
            logging.warning("DataFrame de totalizadores (Saida) vazio. Aba 'Totalizadores_Saida' não será gerada.")
            
        # --- GERAÇÃO DA ABA 'Dados_CTe_SPED' (D190 Bruto e Limpo) ---
        if not df_cte_bruto_aba.empty:
            logging.info("Gerando aba 'Dados_CTe_SPED' (motor openpyxl)...")
            df_cte_bruto_aba.to_excel(writer, sheet_name='Dados_CTe_SPED', index=False)
            ws_cte = writer.sheets['Dados_CTe_SPED']

            col_formats_cte = {}
            for col_idx, col_name in enumerate(df_cte_bruto_aba.columns):
                num_format_to_apply = None
                width = 18
                
                # As colunas 'VL_RED_BC_SPED_D190' e 'COD_OBS_SPED_D190' não existem mais aqui
                if col_name in ['VL_OPR_SPED_D190', 'VL_BC_ICMS_SPED_D190', 'VL_ICMS_SPED_D190']:
                    num_format_to_apply = format_currency
                    width = 19
                elif col_name == 'ALIQ_ICMS_SPED_D190':
                    num_format_to_apply = format_aliquota 
                    width = 12
                elif col_name == 'CHV_CTE': 
                    width = 48
                elif col_name in ['CST_ICMS_SPED_D190', 'CFOP_SPED_D190']:
                    width = 10
                else:
                    width = 15 # Largura padrão
                
                col_formats_cte[col_idx] = (col_name, width, num_format_to_apply)
            
            apply_styles_and_rules_v2(ws_cte, df_cte_bruto_aba, {}, {}, col_formats_cte)
        else:
            logging.warning("DataFrame de CT-e (D190) vazio. Aba 'Dados_CTe_SPED' não será gerada.")

        writer.close() # Salva o arquivo Excel

    except Exception as e:
        logging.exception("Ocorreu uma falha crítica na geração do relatório Excel.")
        if writer is not None and hasattr(writer, 'close') and not writer.closed:
            try:
                writer.close()
            except Exception as close_e:
                logging.error(f"Erro ao tentar fechar o ExcelWriter (openpyxl v2) após falha: {close_e}")
        raise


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