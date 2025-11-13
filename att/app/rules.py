import logging
import pandas as pd
import FreeSimpleGUI as sg
from pathlib import Path
from typing import Dict, Tuple

def ler_regras_acumuladores(caminho_regras: Path) -> pd.DataFrame:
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
    if row['SITUACAO_NOTA'] in ['FALTA XML', 'FALTA NO SPED']: return row['SITUACAO_NOTA']
    status_cols = [col for col in row.index if col.startswith('STATUS_')]
    all_status_values = row[status_cols].values
    if 'DIVERGENTE' in all_status_values: return 'DIVERGENTE'
    if 'REVISAR' in all_status_values or 'REVISAR (Múltiplos)' in all_status_values or row['SITUACAO_NOTA'] == 'SEM CNPJ NO XML': return 'REVISAR'
    return 'OK'
