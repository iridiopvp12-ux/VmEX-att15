import logging
import time
import os
import xml.etree.ElementTree as ET
import pandas as pd
import numpy as np
import FreeSimpleGUI as sg
from pathlib import Path
from typing import List, Tuple, Any, Dict, Optional
import traceback # Para erros detalhados

df_itens_global: Optional[pd.DataFrame] = None

# --- [NOVA FUNÇÃO HELPER] ---
def _normalize_cnpj_cpf(text: str) -> str:
    """Remove todos os caracteres não numéricos de um texto."""
    if not isinstance(text, str):
        return ''
    return ''.join(filter(str.isdigit, text))

# --- Handler de Logging (Copiado) ---
class MultilineHandler(logging.Handler):
    """Handler do Logging para enviar logs para um elemento Multiline do PySimpleGUI."""
    def __init__(self, multiline_element: sg.Multiline):
        super().__init__()
        self.multiline = multiline_element

    def emit(self, record: logging.LogRecord) -> None:
        """Formata e envia o registro de log para o elemento Multiline."""
        msg = self.format(record)
        try:
            if self.multiline and hasattr(self.multiline, 'Widget') and self.multiline.Widget:
                self.multiline.update(f'{msg}\n', append=True, text_color_for_value='white')
        except Exception as e:
            print(f"Error updating GUI log: {e}")
            pass

# --- Função setup_logging (Copiada e Ajustada) ---
def setup_logging(base_path: Path, multiline_element: Optional[sg.Multiline] = None, username: Optional[str] = None) -> Optional[Path]:
    """Configura o logging para arquivo e (opcionalmente) para a interface."""
    logs_dir: Path = base_path / 'Logs_Analisador' # Mantém a mesma pasta, mas nome do arquivo muda
    log_filename_path: Optional[Path] = None
    try:
        logs_dir.mkdir(parents=True, exist_ok=True)
        timestamp = time.strftime("%Y-%m-%d_%H-%M-%S")
        # Username já virá com sufixo (ex: 'admin_industrias') da UI
        log_filename = f'analise_{username or "unknown_industrias"}_{timestamp}.log'
        log_filename_path = logs_dir / log_filename
    except OSError as e:
        sg.popup_error(f"Não foi possível criar a pasta de logs.\nVerifique as permissões.\nCaminho: {logs_dir}\nErro: {e}", title="Erro de Log")
    except Exception as e:
        sg.popup_error(f"Erro inesperado ao configurar caminho do log:\n{e}", title="Erro de Log")

    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    if logger.hasHandlers():
        logger.handlers.clear()

    if log_filename_path:
        try:
            file_handler = logging.FileHandler(log_filename_path, encoding='utf-8')
            file_formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
            file_handler.setFormatter(file_formatter)
            logger.addHandler(file_handler)
        except IOError as e:
            sg.popup_error(f"Não foi possível escrever no arquivo de log: {e}", title="Erro de Log")
            log_filename_path = None
        except Exception as e:
             sg.popup_error(f"Erro inesperado ao criar FileHandler: {e}", title="Erro de Log")
             log_filename_path = None

    if multiline_element:
        try:
            multiline_handler = MultilineHandler(multiline_element)
            multiline_formatter = logging.Formatter('[%(asctime)s] %(message)s', '%H:%M:%S')
            multiline_handler.setFormatter(multiline_formatter)
            logger.addHandler(multiline_handler)
        except Exception as e:
             print(f"Erro ao configurar MultilineHandler: {e}")

    if not logger.hasHandlers():
        print("[WARN] Nenhum handler de logging foi configurado.")

    if username: logging.info(f"Usuário '{username}' iniciou a sessão (Indústrias).")
    return log_filename_path

# --- Função extrair_dados_sped (Copiada) ---
def extrair_dados_sped(caminho_arquivo_sped: Path) -> pd.DataFrame:
    """Lê e processa registros C100 e C170 do arquivo SPED."""
    logging.info('Lendo e processando arquivo SPED...')
    dados_completos = []
    current_invoice_data: Dict[str, Any] = {}
    current_cfops: set[str] = set()
    try:
        # Tenta com latin-1, mas pode precisar de fallback para utf-8 em alguns casos
        encoding_to_try = 'latin-1'
        try:
            f = open(caminho_arquivo_sped, 'r', encoding=encoding_to_try)
            # Processa as linhas (código omitido por brevidade - é igual ao original)
            for linha in f:
                campos = linha.strip().split('|')
                reg_type = campos[1] if len(campos) > 1 else None
                if reg_type == 'C100':
                    if current_invoice_data:
                        current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops))) if current_cfops else ''
                        dados_completos.append(current_invoice_data)
                    current_cfops = set()
                    # Zera o dict antes de preencher
                    current_invoice_data = {}
                    if len(campos) > 9: current_invoice_data['CHV_NFE'] = campos[9]
                    if len(campos) > 12: current_invoice_data['VL_DOC_SPED'] = campos[12]
                    if len(campos) > 22: current_invoice_data['ICMS_SPED'] = campos[22]
                    if len(campos) > 23: current_invoice_data['ICMS_ST_SPED'] = campos[23]
                    if len(campos) > 25: current_invoice_data['IPI_SPED'] = campos[25]
                    if len(campos) > 26: current_invoice_data['PIS_SPED'] = campos[26]
                    if len(campos) > 27: current_invoice_data['COFINS_SPED'] = campos[27]
                    # Inicializa outros campos com '0,00' para evitar erros posteriores
                    for key in ['FCP_ST_SPED', 'IPI_DEVOL_SPED', 'ICMS_SN_SPED', 'ICMS_MONO_SPED']:
                        if key not in current_invoice_data: current_invoice_data[key] = '0,00'

                elif reg_type == 'C170' and current_invoice_data: # Só adiciona CFOP se C100 foi válido
                    if len(campos) > 11 and campos[11]: current_cfops.add(campos[11])
            f.close()

        except UnicodeDecodeError:
            logging.warning(f"Falha ao ler SPED com {encoding_to_try}. Tentando utf-8...")
            encoding_to_try = 'utf-8'
            # Repete a leitura com utf-8 (código omitido por brevidade)
            with open(caminho_arquivo_sped, 'r', encoding=encoding_to_try) as f:
                for linha in f:
                    # ... (mesma lógica de C100/C170 acima) ...
                    campos = linha.strip().split('|')
                    reg_type = campos[1] if len(campos) > 1 else None
                    if reg_type == 'C100':
                        if current_invoice_data:
                            current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops))) if current_cfops else ''
                            dados_completos.append(current_invoice_data)
                        current_cfops = set(); current_invoice_data = {}
                        if len(campos) > 9: current_invoice_data['CHV_NFE'] = campos[9]
                        if len(campos) > 12: current_invoice_data['VL_DOC_SPED'] = campos[12]
                        if len(campos) > 22: current_invoice_data['ICMS_SPED'] = campos[22]
                        if len(campos) > 23: current_invoice_data['ICMS_ST_SPED'] = campos[23]
                        if len(campos) > 25: current_invoice_data['IPI_SPED'] = campos[25]
                        if len(campos) > 26: current_invoice_data['PIS_SPED'] = campos[26]
                        if len(campos) > 27: current_invoice_data['COFINS_SPED'] = campos[27]
                        for key in ['FCP_ST_SPED', 'IPI_DEVOL_SPED', 'ICMS_SN_SPED', 'ICMS_MONO_SPED']:
                            if key not in current_invoice_data: current_invoice_data[key] = '0,00'
                    elif reg_type == 'C170' and current_invoice_data:
                        if len(campos) > 11 and campos[11]: current_cfops.add(campos[11])


        # Adiciona a última nota lida
        if current_invoice_data and 'CHV_NFE' in current_invoice_data and current_invoice_data['CHV_NFE']: # Garante que a última nota é válida
             current_invoice_data['CFOP_SPED'] = '/'.join(sorted(list(current_cfops))) if current_cfops else ''
             dados_completos.append(current_invoice_data)

    except FileNotFoundError:
        raise FileNotFoundError(f"Arquivo SPED não encontrado em: {caminho_arquivo_sped}")
    except Exception as e:
        raise Exception(f"Erro inesperado ao ler o arquivo SPED ({encoding_to_try}): {e}")

    if not dados_completos:
        raise ValueError("Nenhum registro C100 válido foi encontrado no SPED.") # Use ValueError

    df_sped = pd.DataFrame(dados_completos)

    # Colunas que DEVEM ser numéricas
    cols_numericas_sped = ['VL_DOC_SPED', 'ICMS_SPED', 'ICMS_ST_SPED', 'IPI_SPED', 'PIS_SPED', 'COFINS_SPED', 'IPI_DEVOL_SPED', 'FCP_ST_SPED', 'ICMS_SN_SPED', 'ICMS_MONO_SPED']
    for col in cols_numericas_sped:
        # Garante que a coluna existe antes de converter
        if col in df_sped.columns:
            df_sped[col] = pd.to_numeric(df_sped[col].astype(str).str.replace(',', '.'), errors='coerce').fillna(0).round(2)
        else:
             df_sped[col] = 0.0 # Cria a coluna com zeros se não existir

    # Preenche outras colunas (como CHV_NFE, CFOP_SPED) com string vazia
    for col in df_sped.columns:
        if col not in cols_numericas_sped:
            df_sped[col] = df_sped[col].fillna('')

    # Remove duplicatas pela chave da NFE
    if 'CHV_NFE' in df_sped.columns:
        df_sped.drop_duplicates(subset=['CHV_NFE'], keep='first', inplace=True)
        # Remove linhas onde a chave é vazia após a leitura
        df_sped = df_sped[df_sped['CHV_NFE'] != '']

    logging.info(f"Leitura SPED concluída. {len(df_sped)} notas únicas encontradas.")
    return df_sped

# --- Função processar_pasta_xml (Atualizada para ignorar CTe) ---
def processar_pasta_xml(pasta_xmls: Path, window: sg.Window) -> pd.DataFrame:
    """Lê arquivos XML de uma pasta e extrai dados totais e de itens."""
    logging.info(f'Lendo arquivos XML da pasta: {pasta_xmls}')
    dados_totais: List[Dict[str, Any]] = []
    dados_itens: List[Dict[str, Any]] = []
    
    # Adicionado namespace 'cte' para verificação
    ns = {
        'nfe': 'http://www.portalfiscal.inf.br/nfe', # Namespace padrão NFe
        'cte': 'http://www.portalfiscal.inf.br/cte'  # Namespace padrão CTe
    }

    # Funções auxiliares aninhadas (get_text, get_float)
    def get_text(element: Optional[ET.Element], path: str, default: str = '') -> str:
        if element is None: return default
        try:
            # Tenta encontrar o nó. Note que 'ns' será passado implicitamente
            node = element.find(path, ns) 
            return node.text.strip() if node is not None and node.text is not None else default
        except AttributeError: # Caso encontre algo que não é um Elemento
            return default
            
    def get_float(element: Optional[ET.Element], path: str, default: float = 0.0) -> float:
        text_val = get_text(element, path, '') # get_text já usa o 'ns'
        if not text_val: return default
        try:
            # Tenta substituir vírgula por ponto e converter para float
            return round(float(text_val.replace(',', '.')), 2)
        except (ValueError, TypeError):
            return default # Retorna default se a conversão falhar

    try:
        # Busca arquivos .xml e .XML (case-insensitive no glob não é padrão)
        lista_arquivos_xml = list(pasta_xmls.glob('*.xml')) + list(pasta_xmls.glob('*.XML'))
        if not lista_arquivos_xml: # Verifica se a lista está vazia
            raise FileNotFoundError(f"Nenhum arquivo .xml ou .XML encontrado em '{pasta_xmls}'.")
    except FileNotFoundError as e: # Captura o erro específico do glob ou verificação
        raise FileNotFoundError(e) # Re-levanta o erro com a mensagem original
    except Exception as e:
        raise Exception(f"Erro ao listar arquivos XML em {pasta_xmls}: {e}")


    total_files = len(lista_arquivos_xml)
    logging.info(f"Encontrados {total_files} arquivos .xml/.XML para processar.")
    # Atualiza a barra de progresso na UI
    if window: window.write_event_value('-PROGRESS_UPDATE-', (0, total_files))

    arquivos_com_erro = 0
    for i, arquivo in enumerate(lista_arquivos_xml):
        try:
            tree = ET.parse(str(arquivo))
            root = tree.getroot()

            # Tenta encontrar infNFe
            inf_nfe = root.find('.//{%s}infNFe' % ns['nfe'])

            # Início da Lógica para ignorar CT-e
            if inf_nfe is None:
                # Se não achou <infNFe>, verifica se é um CT-e (procurando <infCte>)
                inf_cte = root.find('.//{%s}infCte' % ns['cte'])

                if inf_cte is not None:
                    # É um CT-e. Ignora silenciosamente (apenas log info).
                    logging.info(f"Arquivo CT-e ignorado (tag <infCte> encontrada): {arquivo.name}")
                    # Não incrementa 'arquivos_com_erro', pois não é um erro
                    continue # Pula para o próximo arquivo
                else:
                    # Não é NFe nem CTe. Loga como erro.
                    logging.warning(f"Tag <infNFe> não encontrada (e não é CT-e): {arquivo.name}. Pulando.")
                    if window: window.write_event_value('-XML_PARSE_ERROR-', f"(Tag <infNFe> ausente) {arquivo.name}")
                    arquivos_com_erro += 1
                    continue
            # Fim da Lógica para ignorar CT-e

            # Se chegou aqui, inf_nfe NÃO é None e o processamento da NFe continua
            
            chave_nfe = inf_nfe.attrib.get('Id', '').replace('NFe', '')
            if not chave_nfe or len(chave_nfe) != 44:
                logging.warning(f"Chave NFe inválida ou ausente no XML: {arquivo.name}. Chave='{chave_nfe}'. Pulando.")
                if window: window.write_event_value('-XML_PARSE_ERROR-', f"(Chave NFe inválida) {arquivo.name}")
                arquivos_com_erro += 1
                continue

            ide = inf_nfe.find('{%s}ide' % ns['nfe'])
            emit = inf_nfe.find('{%s}emit' % ns['nfe'])
            icms_tot_element = inf_nfe.find('.//{%s}ICMSTot' % ns['nfe']) # Busca dentro de infNFe

            numero_nf = get_text(ide, '{%s}nNF' % ns['nfe'])
            # Prioriza CNPJ, usa CPF como fallback
            cnpj_emitente = get_text(emit, '{%s}CNPJ' % ns['nfe'], default=get_text(emit, '{%s}CPF' % ns['nfe']))

            # Dados totais dos impostos
            dados_impostos: Dict[str, float] = {
                'VL_DOC_XML': get_float(icms_tot_element, '{%s}vNF' % ns['nfe']),
                'ICMS_XML': get_float(icms_tot_element, '{%s}vICMS' % ns['nfe']),
                'ICMS_ST_XML': get_float(icms_tot_element, '{%s}vST' % ns['nfe']),
                'IPI_XML': get_float(icms_tot_element, '{%s}vIPI' % ns['nfe']),
                'IPI_DEVOL_XML': get_float(icms_tot_element, '{%s}vIPIDevol' % ns['nfe']),
                'FCP_ST_XML': get_float(icms_tot_element, '{%s}vFCPST' % ns['nfe']),
                # Inicializa outros campos que serão calculados a partir dos itens
                'ICMS_SN_XML': 0.0,
                'ICMS_MONO_XML': 0.0,
            }

            cfops_set: set[str] = set()
            icms_sn_total_itens: float = 0.0
            icms_mono_total_itens: float = 0.0

            # Processamento dos itens (<det>)
            itens_list = root.findall('.//{%s}det' % ns['nfe'])
            if not itens_list:
                logging.warning(f"Nenhum item (<det>) encontrado no XML: {chave_nfe}. Pulando itens.")

            for item in itens_list:
                prod = item.find('{%s}prod' % ns['nfe'])
                imposto = item.find('{%s}imposto' % ns['nfe'])
                if prod is None or imposto is None: continue # Pula item se faltar prod ou imposto

                cfop_text = get_text(prod, '{%s}CFOP' % ns['nfe']); cfops_set.add(cfop_text)
                cst_icms_xml = ''; vlr_bc_icms_xml = 0.0; p_icms_xml = 0.0

                # Busca CST/CSOSN, vBC, pICMS dentro do grupo ICMS (qualquer que seja o tipo: ICMS00, ICMS10, ...)
                icms_element = imposto.find('{%s}ICMS' % ns['nfe'])
                if icms_element is not None:
                    # Pega o primeiro filho direto do ICMS (ex: <ICMS00>, <ICMS10>, <ICMSSN101>)
                    icms_type_tag = next(iter(icms_element), None) # Pega o primeiro filho
                    if icms_type_tag is not None:
                        # Tenta pegar CST ou CSOSN (CSOSN é mais comum em Simples Nacional)
                        cst_icms_xml = get_text(icms_type_tag, '{%s}CST' % ns['nfe'], default=get_text(icms_type_tag, '{%s}CSOSN' % ns['nfe']))
                        vlr_bc_icms_xml = get_float(icms_type_tag, '{%s}vBC' % ns['nfe'])
                        p_icms_xml_raw = get_float(icms_type_tag, '{%s}pICMS' % ns['nfe'])
                        # Converte alíquota para decimal (divide por 100)
                        if p_icms_xml_raw > 0: p_icms_xml = round(p_icms_xml_raw / 100.0, 4) # Mais casas decimais

                # Soma Crédito Simples Nacional e ICMS Monofásico dos itens
                icms_sn_total_itens += get_float(imposto.find('.//{%s}vCredICMSSN' % ns['nfe'], ns), '.') # Busca em qualquer nível dentro de imposto
                icms_mono_total_itens += get_float(imposto.find('.//{%s}vICMSMono' % ns['nfe'], ns), '.') # Busca vICMSMono

                # Coleta outros valores dos itens
                vlr_unit_base = get_float(prod, '{%s}vUnCom' % ns['nfe'])
                quantidade = get_float(prod, '{%s}qCom' % ns['nfe'])
                vlr_frete_item = get_float(prod, '{%s}vFrete' % ns['nfe'])
                vlr_seguro_item = get_float(prod, '{%s}vSeg' % ns['nfe'])
                vlr_desconto_item = get_float(prod, '{%s}vDesc' % ns['nfe'])
                vlr_outras_desp = get_float(prod, '{%s}vOutro' % ns['nfe'])
                vlr_icms_item = get_float(imposto.find('.//{%s}vICMS' % ns['nfe'], ns), '.') # Busca vICMS
                vlr_icms_st_item = get_float(imposto.find('.//{%s}vICMSST' % ns['nfe'], ns), '.') # Busca vICMSST
                vlr_fcp_st_item = get_float(imposto.find('.//{%s}vFCPST' % ns['nfe'], ns), '.') # Busca vFCPST
                vlr_ipi_item = get_float(imposto.find('.//{%s}vIPI' % ns['nfe'], ns), '.') # Busca vIPI
                vlr_pis_item = get_float(imposto.find('.//{%s}vPIS' % ns['nfe'], ns), '.') # Busca vPIS
                vlr_cofins_item = get_float(imposto.find('.//{%s}vCOFINS' % ns['nfe'], ns), '.') # Busca vCOFINS

                # Cálculo de VLR_PROD (igual ao original)
                vlr_prod_calculado = round((vlr_unit_base * quantidade) + vlr_ipi_item + vlr_icms_st_item + vlr_fcp_st_item + vlr_frete_item + vlr_seguro_item - vlr_desconto_item + vlr_outras_desp, 2)

                # Monta dicionário de dados do item
                item_data: Dict[str, Any] = {
                    'CHV_NFE': chave_nfe, 'CNPJ_EMITENTE': cnpj_emitente, 'NUM_NF': numero_nf, # Add NUM_NF aqui também
                    'N_ITEM': item.attrib.get('nItem', ''), 'COD_PROD': get_text(prod, '{%s}cProd' % ns['nfe']),
                    'DESC_PROD': get_text(prod, '{%s}xProd' % ns['nfe']), 'NCM': get_text(prod, '{%s}NCM' % ns['nfe']),
                    'cBenef': get_text(prod, '{%s}cBenef' % ns['nfe']), 'CFOP': cfop_text,
                    'QTD': quantidade, 'UNID': get_text(prod, '{%s}uCom' % ns['nfe']), 'VLR_UNIT': vlr_unit_base,
                    'VLR_PROD': vlr_prod_calculado, 'VLR_ICMS': vlr_icms_item, 'VLR_ICMS_ST': vlr_icms_st_item,
                    'VLR_FCP_ST': vlr_fcp_st_item, 'VLR_IPI': vlr_ipi_item, 'VLR_PIS': vlr_pis_item,
                    'VLR_COFINS': vlr_cofins_item, 'VLR_TOTAL_NF': dados_impostos['VL_DOC_XML'],
                    'CST_ICMS_XML': cst_icms_xml, 'VLR_BC_ICMS_XML': vlr_bc_icms_xml, 'pICMS_XML': p_icms_xml
                }
                dados_itens.append(item_data)
            # Fim do loop de itens

            # Atualiza totais de ICMS SN e Mono com os valores somados dos itens
            dados_impostos['ICMS_SN_XML'] = round(icms_sn_total_itens, 2)
            dados_impostos['ICMS_MONO_XML'] = round(icms_mono_total_itens, 2)

            # Monta linha completa para os totais
            linha_completa: Dict[str, Any] = {
                'CHV_NFE': chave_nfe,
                'NUM_NF': numero_nf,
                'CNPJ_EMITENTE': cnpj_emitente,
                'CFOP_XML': '/'.join(sorted(list(filter(None, cfops_set)))) if cfops_set else '', # Junta CFOPs dos itens
            }
            linha_completa.update(dados_impostos) # Adiciona os totais de impostos
            dados_totais.append(linha_completa)

        except ET.ParseError:
            logging.warning(f"Ignorando XML mal formatado: {arquivo.name}")
            if window: window.write_event_value('-XML_PARSE_ERROR-', arquivo.name)
            arquivos_com_erro += 1
            continue
        except Exception as e:
            logging.error(f"Erro inesperado ao processar o XML {arquivo.name}: {e}")
            logging.error(traceback.format_exc()) # Loga o traceback completo
            arquivos_com_erro += 1
            continue
        finally:
            # Atualiza UI a cada XML processado (ou com erro)
            if window: window.write_event_value('-PROGRESS_UPDATE-', (i + 1, total_files))

    if not dados_totais:
        raise ValueError("Nenhum XML válido (NFe) foi processado ou todos resultaram em erro.")

    if arquivos_com_erro > 0:
        logging.warning(f"{arquivos_com_erro} de {total_files} arquivos XML não puderam ser processados devido a erros.")

    df_totais = pd.DataFrame(dados_totais)
    # Define df_itens_global (necessário para as abas do relatório)
    global df_itens_global
    df_itens_global = pd.DataFrame(dados_itens) if dados_itens else pd.DataFrame() # Cria DF vazio se não houver itens

    logging.info(f"Processamento XML concluído. {len(df_totais)} notas totais e {len(df_itens_global)} itens lidos.")
    return df_totais

# --- Função ler_regras_acumuladores (CORRIGIDA PARA NORMALIZAÇÃO E CSV) ---
def ler_regras_acumuladores(caminho_regras: Path) -> pd.DataFrame:
    """Lê o arquivo CSV ou Excel com as regras CNPJ/CFOP x Acumulador."""
    logging.info(f'Lendo arquivo de regras de acumuladores: {caminho_regras.name}')
    try:
        dtype_map = {'CNPJ_CPF': str, 'CFOP': str, 'ACUMULADOR': str}
        # Verifica extensão (case-insensitive)
        suffix = caminho_regras.suffix.lower()
        if suffix == '.csv':
            # --- [ALTERAÇÃO NA LEITURA CSV] ---
            try:
                # 1. Tenta detectar separador (sep=None)
                df = pd.read_csv(caminho_regras, dtype=dtype_map, sep=None, engine='python', encoding='utf-8-sig')
                # Se detectou errado e só veio 1 coluna, mas esperamos 3, força erro
                if len(df.columns) < len(dtype_map): 
                    logging.warning(f"Detecção automática de separador falhou (colunas: {df.columns.tolist()}).")
                    raise ValueError("Detecção de separador falhou, poucas colunas.")
            except Exception as e_auto:
                logging.warning(f"Falha ao ler CSV com detecção automática/utf-8 ({e_auto}). Tentando ','...")
                try:
                    # 2. Tenta vírgula (padrão do arquivo do usuário)
                    df = pd.read_csv(caminho_regras, dtype=dtype_map, sep=',', encoding='utf-8-sig')
                except Exception as e_comma:
                    logging.warning(f"Falha ao ler CSV com ',' ({e_comma}). Tentando ';' e latin-1...")
                    try:
                        # 3. Fallback para ; e latin-1
                        df = pd.read_csv(caminho_regras, dtype=dtype_map, sep=';', encoding='latin-1')
                    except Exception as e_csv_fallback:
                        raise ValueError(f"Não foi possível ler o arquivo CSV. Verifique o formato, separador e codificação. Erro: {e_csv_fallback}")
            # --- [FIM DA ALTERAÇÃO] ---

        elif suffix in ['.xlsx', '.xls']:
            try:
                # Tenta ler a aba específica primeiro
                df = pd.read_excel(caminho_regras, sheet_name='CNPJ/CFOP (SPED)', dtype=dtype_map)
            except Exception:
                try:
                    logging.warning("Aba 'CNPJ/CFOP (SPED)' não encontrada. Lendo a primeira aba.")
                    df = pd.read_excel(caminho_regras, dtype=dtype_map) # Lê a primeira aba
                except Exception as e_excel:
                       raise ValueError(f"Não foi possível ler o arquivo Excel ({caminho_regras.name}). Verifique se o arquivo está corrompido ou se a aba correta existe. Erro: {e_excel}")
        else:
            raise ValueError(f"Formato de arquivo de regras não suportado: '{suffix}'. Use .csv, .xlsx ou .xls")

        required_cols = ['CNPJ_CPF', 'CFOP', 'ACUMULADOR']
        # Limpa espaços extras nos nomes das colunas
        df.columns = df.columns.str.strip()

        # Verifica se as colunas obrigatórias existem
        missing_cols = [col for col in required_cols if col not in df.columns]
        if missing_cols:
            raise ValueError(f"O arquivo de regras ({caminho_regras.name}) não contém as colunas obrigatórias: {', '.join(missing_cols)}. Colunas encontradas: {df.columns.tolist()}")

        # Converte colunas obrigatórias para string e remove espaços
        for col in required_cols:
            df[col] = df[col].astype(str).str.strip()

        # --- [ALTERAÇÃO DE NORMALIZAÇÃO] ---
        # NORMALIZA a coluna CNPJ_CPF (remove pontuação)
        if 'CNPJ_CPF' in df.columns:
            df['CNPJ_CPF'] = df['CNPJ_CPF'].apply(_normalize_cnpj_cpf)
        # --- [FIM DA ALTERAÇÃO] ---
            
        df.dropna(subset=required_cols, inplace=True) # Remove linhas onde a normalização falhou ou dados estão vazios

        # Trata a coluna ACUMULADOR para remover ".0" se for número inteiro
        if 'ACUMULADOR' in df.columns:
             df['ACUMULADOR'] = df['ACUMULADOR'].apply(
                 lambda x: str(int(float(x))) if isinstance(x, str) and x.replace('.', '', 1).isdigit() and float(x) == int(float(x)) else str(x)
             )
             # Remove ".0" de floats que foram lidos como string
             df['ACUMULADOR'] = df['ACUMULADOR'].str.replace(r'\.0$', '', regex=True)

        duplicates = df.duplicated(subset=['CNPJ_CPF', 'CFOP'], keep=False)
        if duplicates.any():
             logging.warning(f"Encontradas regras duplicadas (mesmo CNPJ_CPF e CFOP) no arquivo '{caminho_regras.name}'. O acumulador será marcado como 'REVISAR' para essas entradas.")
             df.loc[duplicates, 'ACUMULADOR'] = 'REVISAR'

        # Remove duplicatas mantendo a primeira ocorrência (ou a marcada como 'REVISAR')
        df.drop_duplicates(subset=['CNPJ_CPF', 'CFOP'], keep='first', inplace=True)

        logging.info(f"Leitura de regras concluída. {len(df)} regras únicas de acumuladores carregadas.")
        return df
    except FileNotFoundError:
        raise FileNotFoundError(f"Arquivo de regras não encontrado em: {caminho_regras}")
    except ImportError: # openpyxl ou xlrd podem não estar instalados
        sg.popup_error("A biblioteca 'openpyxl' (para .xlsx) e/ou 'xlrd' (para .xls legado) é necessária.\n\nInstale com:\npip install openpyxl xlrd", title="Dependência Faltando");
        raise # Re-levanta a exceção para parar a execução
    except Exception as e:
        logging.error(f"Erro ao processar o arquivo de regras '{caminho_regras.name}': {e}")
        logging.error(traceback.format_exc())
        raise # Re-levanta a exceção

# --- Função check_cfop_status (Copiada) ---
def check_cfop_status(row: pd.Series) -> str:
    """Compara CFOPs do XML e SPED, considerando conversões de entrada."""
    xml_cfops_str = str(row.get('CFOP_XML', ''))
    sped_cfops_str = str(row.get('CFOP_SPED', ''))

    # Trata casos onde um ou ambos podem ser vazios ou NaN
    if pd.isna(xml_cfops_str) or not xml_cfops_str: xml_cfops_str = ''
    if pd.isna(sped_cfops_str) or not sped_cfops_str: sped_cfops_str = ''

    xml_cfops = set(filter(None, xml_cfops_str.split('/')))
    sped_cfops = set(filter(None, sped_cfops_str.split('/')))

    # Casos triviais
    if not xml_cfops and not sped_cfops: return 'N/A' # Ambos vazios
    if not xml_cfops or not sped_cfops: return 'DIVERGENTE' # Apenas um preenchido

    # Caso simples: um CFOP em cada
    if len(xml_cfops) == 1 and len(sped_cfops) == 1:
        xml_cfop = list(xml_cfops)[0]
        sped_cfop = list(sped_cfops)[0]

        # Verifica se são números válidos de 4 dígitos
        if not (xml_cfop.isdigit() and len(xml_cfop) == 4 and sped_cfop.isdigit() and len(sped_cfop) == 4):
            return 'REVISAR (Formato Inválido)'

        # Aplica regra de conversão de entrada
        expected_sped_cfop = xml_cfop
        if xml_cfop.startswith('5'): expected_sped_cfop = '1' + xml_cfop[1:]
        elif xml_cfop.startswith('6'): expected_sped_cfop = '2' + xml_cfop[1:]
        elif xml_cfop.startswith('7'): expected_sped_cfop = '3' + xml_cfop[1:]
        # CFOPs iniciados com 1, 2, 3 não mudam

        return 'OK' if sped_cfop == expected_sped_cfop else 'DIVERGENTE'

    # Caso complexo: múltiplos CFOPs
    else:
        expected_sped_equivalents = set()
        valid_format = True
        for cfop in xml_cfops:
            if not (cfop.isdigit() and len(cfop) == 4):
                valid_format = False; break # Formato inválido no XML
            if cfop.startswith('5'): expected_sped_equivalents.add('1' + cfop[1:])
            elif cfop.startswith('6'): expected_sped_equivalents.add('2' + cfop[1:])
            elif cfop.startswith('7'): expected_sped_equivalents.add('3' + cfop[1:])
            else: expected_sped_equivalents.add(cfop) # Mantém 1, 2, 3

        if not valid_format: return 'REVISAR (Formato Inválido XML)'

        # Verifica formato dos CFOPs do SPED também
        for cfop in sped_cfops:
            if not (cfop.isdigit() and len(cfop) == 4):
                return 'REVISAR (Formato Inválido SPED)'

        # Compara os conjuntos
        if sped_cfops == expected_sped_equivalents:
            return 'OK (Múltiplos)'
        else:
            # Tenta dar mais detalhes sobre a divergência
            faltando_no_sped = expected_sped_equivalents - sped_cfops
            extras_no_sped = sped_cfops - expected_sped_equivalents
            if faltando_no_sped and extras_no_sped:
                return 'REVISAR (Múltiplos - Misturado)'
            elif faltando_no_sped:
                return 'REVISAR (Múltiplos - Falta no SPED)'
            elif extras_no_sped:
                return 'REVISAR (Múltiplos - Extra no SPED)'
            else: # Deveria ser igual se chegou aqui, mas por segurança
                return 'REVISAR (Múltiplos - Inconsistente)'

# --- Função calcular_status_geral (Copiada) ---
def calcular_status_geral(row: pd.Series) -> str:
    """Calcula o status geral da nota baseado nos status individuais."""
    # Status que indicam problema fundamental (não adianta checar o resto)
    if row.get('SITUACAO_NOTA') in ['FALTA XML', 'FALTA NO SPED']:
        return row['SITUACAO_NOTA']
    if row.get('SITUACAO_NOTA') == 'SEM CNPJ NO XML':
       return 'REVISAR' # Requer atenção manual

    # Coleta todos os status individuais gerados (exclui os 'N/A (Não Validado)')
    status_cols = [col for col in row.index if col.startswith('STATUS_') and col != 'STATUS_GERAL']
    all_status_values = [row[col] for col in status_cols if pd.notna(row.get(col)) and row[col] != 'N/A (Não Validado)']

    # Prioriza o pior status
    if any('DIVERGENTE' in str(s) for s in all_status_values): # Pega DIVERGENTE
        return 'DIVERGENTE'
    if any('REVISAR' in str(s) for s in all_status_values): # Pega REVISAR, REVISAR (Múltiplos), etc.
        return 'REVISAR'
    # Se não achou problemas e a situação é OK, então está OK
    if row.get('SITUACAO_NOTA') == 'OK' and all(s == 'OK' or s == 'OK (Múltiplos)' or s == 'N/A' for s in all_status_values):
       return 'OK'

    # Caso padrão (se algo inesperado ocorrer ou status não calculados)
    return 'REVISAR'

def _executar_analise_detalhada_interna(df_itens_xml: pd.DataFrame, arquivo_excel_regras: Path) -> pd.DataFrame:
    """Realiza o 'PROCV' por NCM usando um arquivo Excel de regras detalhadas."""
    logging.info(f"Iniciando cruzamento detalhado com regras NCM: {arquivo_excel_regras.name}")

    if df_itens_xml.empty:
         logging.warning("DataFrame de itens XML está vazio. Pulando análise detalhada NCM.")
         return df_itens_xml # Retorna o DF vazio

    df_regras_detalhadas: Optional[pd.DataFrame] = None
    try:
        if not arquivo_excel_regras.exists():
            raise FileNotFoundError(f"Arquivo de regras detalhadas NCM não encontrado: {arquivo_excel_regras}")

        try:
            # Tenta ler 'Planilha1', depois a primeira aba
            df_regras_detalhadas = pd.read_excel(arquivo_excel_regras, sheet_name='Planilha1')
            logging.info("Regras NCM (Planilha1) lidas com sucesso.")
        except Exception:
            try:
                df_regras_detalhadas = pd.read_excel(arquivo_excel_regras)
                logging.warning(f"'Planilha1' não encontrada em regras NCM. Lendo a primeira aba.")
            except Exception as e_inner:
                raise ValueError(f"Erro ao ler arquivo Excel de regras NCM ({arquivo_excel_regras.name}): {e_inner}")

        if df_regras_detalhadas is None or df_regras_detalhadas.empty:
             raise ValueError("Falha ao carregar ou arquivo de regras NCM vazio.")

        # Limpa nomes das colunas das regras
        df_regras_detalhadas.columns = df_regras_detalhadas.columns.str.strip()
        logging.debug(f"[DEBUG] Colunas regras NCM após limpeza: {df_regras_detalhadas.columns.tolist()}")

        if 'NCM' not in df_regras_detalhadas.columns:
            raise ValueError("Coluna 'NCM' não encontrada no arquivo de regras detalhadas.")

        # Prepara NCMs para merge (string, sem espaços)
        df_itens_xml['NCM'] = df_itens_xml['NCM'].astype(str).str.strip()
        df_regras_detalhadas['NCM'] = df_regras_detalhadas['NCM'].astype(str).str.strip()

        # Seleciona colunas a serem buscadas nas regras (nomes exatos do Excel pós-strip)
        colunas_regras_para_usar = ['NCM', 'PRODUTO', 'ST', 'CST PIS/COFINS', 'MVA ORIGINAL']
        colunas_regras_existentes = [col for col in colunas_regras_para_usar if col in df_regras_detalhadas.columns]
        logging.debug(f"[DEBUG] Colunas NCM selecionadas para merge: {colunas_regras_existentes}")
        if not colunas_regras_existentes or colunas_regras_existentes == ['NCM']:
             logging.warning("Nenhuma coluna útil (além de NCM) encontrada nas regras NCM para merge.")
             return df_itens_xml # Retorna original se não há o que buscar

        # Realiza o merge (left join)
        df_analise = pd.merge(
            df_itens_xml,
            df_regras_detalhadas[colunas_regras_existentes],
            on='NCM',
            how='left',
            suffixes=('_XML', '_REGRA') # Sufixo apenas se houver colisão (PRODUTO_XML vs PRODUTO_REGRA)
        )
        logging.debug(f"[DEBUG] Colunas após merge NCM: {df_analise.columns.tolist()}")

        # Lógica de Tradução PIS/COFINS (se a coluna existir)
        coluna_regras_pis = 'CST PIS/COFINS'
        if coluna_regras_pis in df_analise.columns:
            logging.info(f"Traduzindo coluna '{coluna_regras_pis}'...")
            # Garante que é string, remove '.0' e espaços
            df_analise[coluna_regras_pis] = df_analise[coluna_regras_pis].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
            conditions = [
                df_analise[coluna_regras_pis] == '4',
                df_analise[coluna_regras_pis] == '6',
                # Adiciona outras condições se necessário
            ]
            choices = [
                'MONOFÁSICO',
                'ALÍQUOTA 0',
                # Adiciona outras traduções
            ]
            # Aplica tradução, default é 'NORMAL' se não for 4 ou 6 e não for vazio/NaN
            df_analise['REGIME_PIS_COFINS'] = np.select(conditions, choices, default='NORMAL')

            df_analise.loc[df_analise[coluna_regras_pis].isna() | (df_analise[coluna_regras_pis] == ''), 'REGIME_PIS_COFINS'] = 'N/A'
            df_analise['REGIME_PIS_COFINS'] = df_analise['REGIME_PIS_COFINS'].fillna('N/A') # Garante que não há NaNs
        else:
            logging.warning(f"Coluna '{coluna_regras_pis}' não encontrada nas regras NCM. Tradução PIS/COFINS ignorada.")
            df_analise['REGIME_PIS_COFINS'] = 'N/A' # Cria coluna vazia

        logging.info("Merge detalhado (Regras NCM) concluído.")
        return df_analise

    except FileNotFoundError as e:
        logging.error(f"Erro na análise detalhada NCM: {e}")
        sg.popup_error(f"Erro: {e}", title="Erro Regras NCM")
        return df_itens_xml # Retorna original em caso de erro de arquivo
    except ValueError as e:
        logging.error(f"Erro na análise detalhada NCM: {e}")
        sg.popup_error(f"Erro ao processar regras NCM:\n{e}", title="Erro Regras NCM")
        return df_itens_xml # Retorna original em caso de erro de valor/coluna
    except Exception as e:
        logging.error(f"Erro inesperado durante a análise detalhada NCM: {e}")
        logging.error(traceback.format_exc())
        sg.popup_error(f"Erro inesperado nas regras NCM:\n{e}", title="Erro Regras NCM")
        return df_itens_xml # Retorna original

def get_acumulador(row: pd.Series, regras_map: Dict[Tuple[str, str], str]) -> str:
    """Busca o acumulador correspondente ao CNPJ e CFOPs da linha."""

    cnpj_raw = row.get('CNPJ_EMITENTE', '')
    cnpj = _normalize_cnpj_cpf(cnpj_raw) # Usa a mesma função helper
    # --- [FIM DA ALTERAÇÃO] ---

    if not cnpj or pd.isna(cnpj): return '' # Retorna vazio se não houver CNPJ

    # Usa CFOP_SPED se existir, senão CFOP_XML
    cfops_str = str(row.get('CFOP_SPED', '')) if pd.notna(row.get('CFOP_SPED')) and row.get('CFOP_SPED') else str(row.get('CFOP_XML', ''))
    cfops = set(filter(None, cfops_str.split('/')))
    if not cfops: return '' # Retorna vazio se não houver CFOPs

    found_acumuladores: set[str] = set()
    acumulador_final = ''

    # Lógica para encontrar o acumulador
    for cfop in cfops:
        # Busca pela combinação normalizada (CNPJ s/ ponto, CFOP como string)
        acumulador = regras_map.get((cnpj, str(cfop)))
        if acumulador:
             found_acumuladores.add(acumulador)

    if not found_acumuladores:
        acumulador_final = '' # Nenhum encontrado
        # print(f"DEBUG: Nenhum acumulador encontrado para CNPJ {cnpj} e CFOPs {cfops}") # Debug
    elif 'REVISAR' in found_acumuladores:
        acumulador_final = 'REVISAR' # Se 'REVISAR' foi encontrado (duplicata nas regras)
    elif len(found_acumuladores) > 1:
        acumulador_final = 'REVISAR' # Mais de um acumulador diferente encontrado para os CFOPs da nota
        logging.warning(f"Múltiplos acumuladores ({found_acumuladores}) encontrados para CNPJ {cnpj} e CFOPs {cfops} na nota {row.get('CHV_NFE', '')}. Marcado como REVISAR.")
    else:
        acumulador_final = found_acumuladores.pop() # Único acumulador encontrado

    return acumulador_final

def executar_analise_completa(
    caminho_sped: Path,
    pasta_xmls: Path,
    caminho_regras: Path,
    window: sg.Window,
    username: str,
    cfop_sem_credito_icms: List[str],
    cfop_sem_credito_ipi: List[str],
    tolerancia_valor: float,
    caminho_regras_detalhadas: Optional[Path] = None,
    # --- NOVO PARÂMETRO ---
    opcoes_selecionadas: Optional[Dict[str, bool]] = None
) -> None:
    """Executa a análise fiscal completa para INDÚSTRIAS, considerando as opções selecionadas."""
    global df_itens_global
    df_itens_global = None # Reseta

    # Define opções padrão se não forem fornecidas
    if opcoes_selecionadas is None:
        logging.warning("Opções de análise não fornecidas. Usando valores padrão (tudo True).")
        opcoes_selecionadas = { # Define todas as chaves conhecidas como True
            '-CHECK_CFOP-': True, '-CHECK_VALORES-': True, '-CHECK_IMPOSTOS-': True,
            '-CHECK_PISCOFINS-': True, '-CHECK_ACUMULADOR-': True, '-CHECK_REGRAS_NCM-': True,
            '-CHECK_REGRA_INDUSTRIA_X-': True, # Exemplo futuro
            '-RELAT_GERAL-': True, '-RELAT_ITENS-': True, '-RELAT_ALIQUOTA-': True, '-RELAT_RESUMO-': True,
        }
    else:
        logging.info(f"Opções de análise recebidas: {opcoes_selecionadas}")

    writer = None # Inicializa writer
    try:
        logging.info(f"Análise (Indústrias) iniciada pelo usuário: {username}.")

        # Etapa 1: Leitura (igual)
        df_sped = extrair_dados_sped(caminho_sped)
        df_xml = processar_pasta_xml(pasta_xmls, window)
        df_regras_acum = ler_regras_acumuladores(caminho_regras)
        regras_map = df_regras_acum.set_index(['CNPJ_CPF', 'CFOP'])['ACUMULADOR'].to_dict()

        # Etapa 2: Cruzamento Inicial e Preenchimento (igual)
        logging.info('Cruzando dados SPED x XML...')
        df_recon = pd.merge(df_xml, df_sped, on='CHV_NFE', how='outer', indicator=True) # Usa indicator

        # Identifica origem das linhas
        df_recon['SITUACAO_NOTA'] = np.select(
            [df_recon['_merge'] == 'left_only', df_recon['_merge'] == 'right_only'],
            ['FALTA NO SPED', 'FALTA XML'],
            default='OK' # Presume OK para 'both'
        )
        df_recon.drop(columns=['_merge'], inplace=True)

        # Preenche NaNs e tipos
        numeric_cols = ['VL_DOC_XML', 'VL_DOC_SPED', 'ICMS_XML', 'ICMS_SPED', 'ICMS_ST_XML', 'ICMS_ST_SPED', 'FCP_ST_XML', 'FCP_ST_SPED', 'ICMS_SN_XML', 'ICMS_SN_SPED', 'ICMS_MONO_XML', 'ICMS_MONO_SPED', 'IPI_XML', 'IPI_SPED', 'IPI_DEVOL_XML', 'IPI_DEVOL_SPED', 'PIS_SPED', 'COFINS_SPED']
        string_cols = [ 'CHV_NFE', 'NUM_NF', 'CNPJ_EMITENTE', 'CFOP_XML', 'CFOP_SPED' ]
        for col in numeric_cols:
             if col not in df_recon.columns: df_recon[col] = 0.0
        for col in string_cols:
             if col not in df_recon.columns: df_recon[col] = ''
        df_recon[numeric_cols] = df_recon[numeric_cols].fillna(0.0).round(2)
        df_recon[string_cols] = df_recon[string_cols].fillna('')

        # Verifica SEM CNPJ NO XML apenas para notas encontradas em ambos
        df_recon.loc[(df_recon['SITUACAO_NOTA'] == 'OK') & (df_recon['CNPJ_EMITENTE'] == ''), 'SITUACAO_NOTA'] = 'SEM CNPJ NO XML'

        # Calcula totais XML (sempre)
        df_recon['ICMS_TOTAL_XML'] = (df_recon['ICMS_XML'] + df_recon['ICMS_SN_XML']).round(2)
        df_recon['IPI_TOTAL_XML'] = (df_recon['IPI_XML'] + df_recon['IPI_DEVOL_XML']).round(2)

        # Etapa 3: Validações Condicionais
        colunas_status_geradas = []

        if opcoes_selecionadas.get('-CHECK_ACUMULADOR-', False):
            logging.info('Aplicando regras de acumuladores...')
            df_recon['ACUMULADOR'] = df_recon.apply(get_acumulador, axis=1, regras_map=regras_map)
        else:
            logging.info('Pulando regras de acumuladores.')
            df_recon['ACUMULADOR'] = ''

        if opcoes_selecionadas.get('-CHECK_CFOP-', False):
            logging.info('Validando CFOPs...')
            df_recon['STATUS_CFOP'] = df_recon.apply(check_cfop_status, axis=1)
            colunas_status_geradas.append('STATUS_CFOP')
        else:
            logging.info('Pulando validação de CFOPs.')
            df_recon['STATUS_CFOP'] = 'N/A (Não Validado)'

        if opcoes_selecionadas.get('-CHECK_VALORES-', False):
            logging.info('Validando Valores Totais...')
            # Só valida valor se a nota existe em ambos os arquivos
            cond_valor_divergente = (df_recon['VL_DOC_XML'] - df_recon['VL_DOC_SPED']).abs() > tolerancia_valor
            df_recon['STATUS_VALOR'] = np.where(cond_valor_divergente & (df_recon['SITUACAO_NOTA'] == 'OK'), 'DIVERGENTE', 'OK')
            # Mantém OK se não for 'OK' a situação (pois a divergência é esperada)
            df_recon.loc[df_recon['SITUACAO_NOTA'] != 'OK', 'STATUS_VALOR'] = 'OK'
            colunas_status_geradas.append('STATUS_VALOR')
        else:
            logging.info('Pulando validação de Valores Totais.')
            df_recon['STATUS_VALOR'] = 'N/A (Não Validado)'

        if opcoes_selecionadas.get('-CHECK_IMPOSTOS-', False):
            logging.info('Validando Impostos...')
            impostos_a_verificar = ['ICMS', 'ICMS_ST', 'IPI', 'FCP_ST', 'ICMS_MONO'] # Adicione outros se necessário
            for imposto in impostos_a_verificar:
                sped_col, status_col = f'{imposto}_SPED', f'STATUS_{imposto}'; xml_col = f'{imposto}_XML'
                xml_total_col = f'{imposto}_TOTAL_XML' if imposto in ['ICMS', 'IPI'] else xml_col
                # Garante colunas
                if sped_col not in df_recon.columns: df_recon[sped_col] = 0.0
                if xml_total_col not in df_recon.columns: df_recon[xml_total_col] = df_recon.get(xml_col, 0.0)

                cond_cfop_sem_credito = pd.Series(False, index=df_recon.index)
                cfop_sped_col_exists = 'CFOP_SPED' in df_recon.columns
                if imposto == 'ICMS' and cfop_sem_credito_icms and cfop_sped_col_exists:
                    cond_cfop_sem_credito = df_recon['CFOP_SPED'].apply(lambda x: isinstance(x, str) and any(cfop in x.split('/') for cfop in cfop_sem_credito_icms))
                elif imposto == 'IPI' and cfop_sem_credito_ipi and cfop_sped_col_exists:
                    cond_cfop_sem_credito = df_recon['CFOP_SPED'].apply(lambda x: isinstance(x, str) and any(cfop in x.split('/') for cfop in cfop_sem_credito_ipi))

                cond_valores_iguais = (df_recon[xml_total_col] - df_recon[sped_col]).abs() <= tolerancia_valor
                # Status inicial baseado na comparação
                df_recon[status_col] = np.where(cond_valores_iguais | cond_cfop_sem_credito, 'OK', 'DIVERGENTE')
                # Só considera DIVERGENTE se a nota existe em ambos (SITUACAO_NOTA == OK)
                df_recon.loc[df_recon['SITUACAO_NOTA'] != 'OK', status_col] = 'N/A' # N/A se falta em um dos lados
                colunas_status_geradas.append(status_col)
        else:
            logging.info('Pulando validação de Impostos.')
            for imposto in ['ICMS', 'ICMS_ST', 'IPI', 'FCP_ST', 'ICMS_MONO']:
                 df_recon[f'STATUS_{imposto}'] = 'N/A (Não Validado)'

        if opcoes_selecionadas.get('-CHECK_PISCOFINS-', False):
            logging.info('Calculando e Validando PIS/COFINS...')
            df_recon['BC_PIS_COFINS_CALC'] = (df_recon['VL_DOC_XML'] - df_recon['ICMS_TOTAL_XML'] - df_recon['ICMS_ST_XML'] - df_recon['FCP_ST_XML'] - df_recon['IPI_TOTAL_XML']).round(2)
            df_recon['BC_PIS_COFINS_CALC'] = df_recon['BC_PIS_COFINS_CALC'].apply(lambda x: max(x, 0))
            df_recon['PIS_CALC'] = (df_recon['BC_PIS_COFINS_CALC'] * 0.0165).round(2)
            df_recon['COFINS_CALC'] = (df_recon['BC_PIS_COFINS_CALC'] * 0.0760).round(2)
            df_recon['STATUS_PIS'] = np.where((df_recon['PIS_CALC'] - df_recon['PIS_SPED']).abs() <= tolerancia_valor, 'OK', 'DIVERGENTE')
            df_recon['STATUS_COFINS'] = np.where((df_recon['COFINS_CALC'] - df_recon['COFINS_SPED']).abs() <= tolerancia_valor, 'OK', 'DIVERGENTE')
            # Só considera DIVERGENTE se a nota existe em ambos
            df_recon.loc[df_recon['SITUACAO_NOTA'] != 'OK', ['STATUS_PIS', 'STATUS_COFINS']] = 'N/A'
            colunas_status_geradas.extend(['STATUS_PIS', 'STATUS_COFINS'])
        else:
            logging.info('Pulando cálculo/validação de PIS/COFINS.')
            df_recon['BC_PIS_COFINS_CALC'] = 0.0; df_recon['PIS_CALC'] = 0.0; df_recon['COFINS_CALC'] = 0.0
            df_recon['STATUS_PIS'] = 'N/A (Não Validado)'; df_recon['STATUS_COFINS'] = 'N/A (Não Validado)'

        # -- Adicione aqui a lógica para outras validações de indústria --
        if opcoes_selecionadas.get('-CHECK_REGRA_INDUSTRIA_X-', False):
            logging.info('Executando Regra Específica Indústria X...')

            pass # Implemente sua lógica
        else:
            # df_recon['STATUS_REGRA_X'] = 'N/A (Não Validado)'
            pass

        # Recalcula Status Geral com base no que foi validado
        logging.info('Calculando Status Geral...')
        df_recon['STATUS_GERAL'] = df_recon.apply(calcular_status_geral, axis=1)

        # Etapa 4: Análise Detalhada NCM (Condicional)
        df_itens_final = df_itens_global.copy() if df_itens_global is not None and not df_itens_global.empty else pd.DataFrame()
        aplicar_regras_ncm = opcoes_selecionadas.get('-CHECK_REGRAS_NCM-', False) and caminho_regras_detalhadas is not None

        if aplicar_regras_ncm and not df_itens_final.empty:
            logging.info("Iniciando análise detalhada (Regras NCM)...")
            try:
                df_itens_final = _executar_analise_detalhada_interna(df_itens_final, caminho_regras_detalhadas)
            except Exception as e:
                logging.warning(f"Falha na análise detalhada NCM: {e}. As colunas da planilha de regras NCM não serão adicionadas.")
                aplicar_regras_ncm = False # Desativa flag se falhar
        elif aplicar_regras_ncm: # Arquivo fornecido, mas df_itens_final vazio
             logging.warning("Solicitado aplicar regras NCM, mas não há dados de itens XML para analisar.")
             aplicar_regras_ncm = False
        else:
             logging.info("Pulando análise detalhada (Regras NCM).")

        if not df_itens_final.empty and not df_recon.empty:
            cols_to_add = ['CHV_NFE'] # Chave é essencial
            if 'ACUMULADOR' in df_recon.columns: cols_to_add.append('ACUMULADOR')
            if 'CFOP_SPED' in df_recon.columns: cols_to_add.append('CFOP_SPED')
            if 'STATUS_CFOP' in df_recon.columns: cols_to_add.append('STATUS_CFOP')
            # Adiciona SITUACAO_NOTA aos itens também, pode ser útil
            if 'SITUACAO_NOTA' in df_recon.columns: cols_to_add.append('SITUACAO_NOTA')

            df_itens_final = pd.merge(df_itens_final, df_recon[cols_to_add], on='CHV_NFE', how='left')
            # Preenche NaNs resultantes
            for col in cols_to_add:
                 if col != 'CHV_NFE' and col in df_itens_final.columns:
                      df_itens_final[col] = df_itens_final[col].fillna('')

            if 'MVA ORIGINAL' in df_itens_final.columns:
                 df_itens_final['MVA ORIGINAL'] = pd.to_numeric(df_itens_final['MVA ORIGINAL'], errors='coerce').fillna(0)


        timestamp_relatorio = time.strftime("%Y%m%d_%H%M%S")
        nome_arquivo_saida = f'Relatorio_Conciliacao_Industrias_{timestamp_relatorio}.xlsx'
        caminho_saida = caminho_sped.parent / nome_arquivo_saida
        logging.info(f"Gerando relatório Excel: {caminho_saida}")

        try:
            writer = pd.ExcelWriter(str(caminho_saida), engine='xlsxwriter')
        except ImportError:
            sg.popup_error("Biblioteca 'XlsxWriter' necessária.", title="Erro")
            raise ImportError("Dependência 'XlsxWriter' não encontrada.")

        workbook = writer.book
        # Formatos
        header_format=workbook.add_format({'bold': True, 'bg_color': '#2D3E50', 'font_color': '#FFFFFF', 'align': 'center', 'valign': 'vcenter', 'border': 1})
        currency_format=workbook.add_format({'num_format': 'R$ #,##0.00'})
        percent_format=workbook.add_format({'num_format': '0.00%'})
        number_format=workbook.add_format({'num_format': '0.00'})
        ok_format=workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})
        divergent_format_red=workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
        revisar_format=workbook.add_format({'bg_color': '#FFEB9C', 'font_color': '#9C6500'})
        multiple_cfop_format=workbook.add_format({'bg_color': '#FFFF00', 'bold': True})
        
        na_format = workbook.add_format({'font_color': '#808080', 'italic': True}) # Formato para N/A

        # -- Aba 'Conciliacao' (Condicional) --
        if opcoes_selecionadas.get('-RELAT_GERAL-', False) and not df_recon.empty:
            logging.info("Gerando aba 'Conciliacao'...")
            colunas_base = ['STATUS_GERAL', 'SITUACAO_NOTA', 'CHV_NFE', 'NUM_NF', 'CNPJ_EMITENTE']
            colunas_opc = []
            if opcoes_selecionadas.get('-CHECK_ACUMULADOR-'): colunas_opc.append('ACUMULADOR')
            if opcoes_selecionadas.get('-CHECK_VALORES-'): colunas_opc.extend(['STATUS_VALOR', 'VL_DOC_XML', 'VL_DOC_SPED'])
            if opcoes_selecionadas.get('-CHECK_CFOP-'): colunas_opc.extend(['STATUS_CFOP', 'CFOP_XML', 'CFOP_SPED'])
            if opcoes_selecionadas.get('-CHECK_IMPOSTOS-'): colunas_opc.extend(['STATUS_ICMS', 'ICMS_TOTAL_XML', 'ICMS_SPED', 'STATUS_ICMS_ST', 'ICMS_ST_XML', 'ICMS_ST_SPED', 'STATUS_FCP_ST', 'FCP_ST_XML', 'FCP_ST_SPED', 'STATUS_IPI', 'IPI_TOTAL_XML', 'IPI_SPED', 'STATUS_ICMS_MONO', 'ICMS_MONO_XML', 'ICMS_MONO_SPED']) # ICMS_MONO incluído
            if opcoes_selecionadas.get('-CHECK_PISCOFINS-'): colunas_opc.extend(['BC_PIS_COFINS_CALC', 'STATUS_PIS', 'PIS_CALC', 'PIS_SPED', 'STATUS_COFINS', 'COFINS_CALC', 'COFINS_SPED'])

            colunas_finais = colunas_base + colunas_opc
            colunas_exist = [c for c in colunas_finais if c in df_recon.columns]
            df_relat_geral = df_recon[colunas_exist].copy()

            df_relat_geral.to_excel(writer, sheet_name='Conciliacao', index=False, startrow=1, header=False)
            ws = writer.sheets['Conciliacao']
            # Formatação (igual, mas aplicada ao df_relat_geral)
            for cn, val in enumerate(df_relat_geral.columns.values): ws.write(0, cn, val, header_format)

            if 'STATUS_GERAL' in df_relat_geral.columns:
                 idx = df_relat_geral.columns.get_loc('STATUS_GERAL')
                 ws.conditional_format(1, idx, len(df_relat_geral), idx, {'type': 'cell', 'criteria': '==', 'value': '"OK"', 'format': ok_format})
                 ws.conditional_format(1, idx, len(df_relat_geral), idx, {'type': 'cell', 'criteria': 'containing', 'value': 'REVISAR', 'format': revisar_format})
                 ws.conditional_format(1, idx, len(df_relat_geral), idx, {'type': 'cell', 'criteria': '==', 'value': '"DIVERGENTE"', 'format': divergent_format_red})
                 ws.conditional_format(1, idx, len(df_relat_geral), idx, {'type': 'cell', 'criteria': '==', 'value': '"FALTA XML"', 'format': divergent_format_red})
                 ws.conditional_format(1, idx, len(df_relat_geral), idx, {'type': 'cell', 'criteria': '==', 'value': '"FALTA NO SPED"', 'format': divergent_format_red})
                 ws.conditional_format(1, idx, len(df_relat_geral), idx, {'type': 'cell', 'criteria': '==', 'value': '"SEM CNPJ NO XML"', 'format': revisar_format})
                 ws.conditional_format(1, idx, len(df_relat_geral), idx, {'type': 'cell', 'criteria': 'containing', 'value': 'N/A', 'format': na_format}) # Formata N/A

            cfop_xml_i = df_relat_geral.columns.get_loc('CFOP_XML') if 'CFOP_XML' in df_relat_geral.columns else -1
            cfop_sped_i = df_relat_geral.columns.get_loc('CFOP_SPED') if 'CFOP_SPED' in df_relat_geral.columns else -1
            status_cfop_i = df_relat_geral.columns.get_loc('STATUS_CFOP') if 'STATUS_CFOP' in df_relat_geral.columns else -1
            for index, row in df_relat_geral.iterrows():
                row_idx_excel = index + 1
                if cfop_xml_i != -1 and isinstance(row.get('CFOP_XML'), str) and '/' in row['CFOP_XML']: ws.write(row_idx_excel, cfop_xml_i, row['CFOP_XML'], multiple_cfop_format)
                if cfop_sped_i != -1 and isinstance(row.get('CFOP_SPED'), str) and '/' in row['CFOP_SPED']: ws.write(row_idx_excel, cfop_sped_i, row['CFOP_SPED'], multiple_cfop_format)
                if status_cfop_i != -1 and isinstance(row.get('STATUS_CFOP'), str) and 'Múltiplos' in row['STATUS_CFOP']: fmt = revisar_format if 'REVISAR' in row['STATUS_CFOP'] else multiple_cfop_format; ws.write(row_idx_excel, status_cfop_i, row['STATUS_CFOP'], fmt)

            for i, col in enumerate(df_relat_geral.columns):
                if any(s in col for s in ['VL_', 'ICMS', 'IPI', 'PIS', 'COFINS', 'FCP', 'BC_']): ws.set_column(i, i, 18, currency_format)
                elif col == 'CHV_NFE': ws.set_column(i, i, 48)
                else: max_l = max(len(str(col)), df_relat_geral[col].astype(str).map(len).max(), 8) + 2; ws.set_column(i, i, max_l)
            ws.freeze_panes(1, 0); ws.autofilter(0, 0, len(df_relat_geral), len(df_relat_geral.columns)-1)
        elif not df_recon.empty:
             logging.info("Pulando geração da aba 'Conciliacao'.")
        else:
             logging.warning("Não foi possível gerar 'Conciliacao', dados de reconciliação vazios.")

        if opcoes_selecionadas.get('-RELAT_ITENS-', False) and not df_itens_final.empty:
            logging.info("Gerando aba 'Itens_XML'...")
            colunas_itens = ['CHV_NFE', 'CNPJ_EMITENTE', 'NUM_NF', 'ACUMULADOR', 'N_ITEM', 'COD_PROD',
                             'DESC_PROD', 'NCM', 'CFOP', 'CFOP_SPED', 'STATUS_CFOP', 'SITUACAO_NOTA',
                             'cBenef', 'QTD', 'UNID', 'VLR_UNIT', 'VLR_PROD',
                             'VLR_ICMS', 'VLR_BC_ICMS_XML', 'pICMS_XML',
                             'VLR_ICMS_ST', 'VLR_FCP_ST', 'VLR_IPI', 'VLR_PIS',
                             'VLR_COFINS', 'VLR_TOTAL_NF']
            colunas_itens_exist = [c for c in colunas_itens if c in df_itens_final.columns]
            df_itens_aba = df_itens_final[colunas_itens_exist].copy()
            df_itens_aba.to_excel(writer, sheet_name='Itens_XML', index=False, startrow=1, header=False)
            ws_itens = writer.sheets['Itens_XML']
            for cn, val in enumerate(df_itens_aba.columns.values): ws_itens.write(0, cn, val, header_format)
            # Formatação (igual)
            for i, col in enumerate(df_itens_aba.columns):
                if 'VLR_' in col: ws_itens.set_column(i, i, 15, currency_format)
                elif col == 'pICMS_XML': ws_itens.set_column(i, i, 10, percent_format)
                else: max_l = max(len(str(col)), df_itens_aba[col].astype(str).map(len).max(), 8) + 2; w = 48 if col=='CHV_NFE' else max_l; ws_itens.set_column(i, i, w)
            ws_itens.freeze_panes(1, 0); ws_itens.autofilter(0, 0, len(df_itens_aba), len(df_itens_aba.columns)-1)
        elif not df_itens_final.empty:
             logging.info("Pulando geração da aba 'Itens_XML'.")
        else:
             logging.warning("Não foi possível gerar 'Itens_XML', dados de itens vazios.")

        if opcoes_selecionadas.get('-RELAT_ALIQUOTA-', False) and aplicar_regras_ncm and not df_itens_final.empty:
            logging.info("Gerando aba 'Aliquota_XML'...")
            colunas_aliq = ['COD_PROD', 'DESC_PROD', 'NCM', 'CFOP',
                            'CST_ICMS_XML', 'VLR_BC_ICMS_XML', 'pICMS_XML',
                            'PRODUTO', 'ST', 'REGIME_PIS_COFINS', 'MVA ORIGINAL']
            colunas_aliq_exist = [c for c in colunas_aliq if c in df_itens_final.columns]
            df_aliq_aba = df_itens_final[colunas_aliq_exist].copy()
            rename_map = {'pICMS_XML': 'Aliquota ICMS (XML)', 'PRODUTO': 'Produto (Regra)', 'REGIME_PIS_COFINS': 'Regime PIS/COFINS (Regra)', 'MVA ORIGINAL': 'MVA Original (Regra)'}
            actual_rename = {k: v for k, v in rename_map.items() if k in df_aliq_aba.columns}
            df_aliq_aba.rename(columns=actual_rename, inplace=True)
            df_aliq_aba.to_excel(writer, sheet_name='Aliquota_XML', index=False, startrow=1, header=False)
            ws_aliq = writer.sheets['Aliquota_XML']
            for cn, val in enumerate(df_aliq_aba.columns.values): ws_aliq.write(0, cn, val, header_format)
            # Formatação (igual)
            for i, col in enumerate(df_aliq_aba.columns):
                 if col == 'Aliquota ICMS (XML)': ws_aliq.set_column(i, i, 18, percent_format)
                 elif col == 'MVA Original (Regra)': ws_aliq.set_column(i, i, 15, number_format)
                 elif col == 'VLR_BC_ICMS_XML': ws_aliq.set_column(i, i, 18, currency_format)
                 else: max_l = max(len(str(col)), df_aliq_aba[col].astype(str).map(len).max(), 8) + 2; ws_aliq.set_column(i, i, max_l)
            ws_aliq.freeze_panes(1, 0); ws_aliq.autofilter(0, 0, len(df_aliq_aba), len(df_aliq_aba.columns)-1)
        elif not df_itens_final.empty:
             logging.info("Pulando geração da aba 'Aliquota_XML'.")
        else:
             logging.warning("Não foi possível gerar 'Aliquota_XML', dados de itens vazios.")


        # -- Aba 'Resumo_Status' (Condicional) --
        if opcoes_selecionadas.get('-RELAT_RESUMO-', False) and not df_recon.empty:
            logging.info("Gerando aba 'Resumo_Status'...")
            resumo = {}
            cols_resumo = [c for c in colunas_status_geradas if c in df_recon.columns] + ['SITUACAO_NOTA']
            for col in cols_resumo:
                 if col in df_recon.columns: resumo[col] = df_recon[col].value_counts().to_dict()
            df_res = pd.DataFrame.from_dict(resumo, orient='index').fillna(0).astype(int)
            df_res.index.name = "Verificação"
            status_order = ['OK', 'DIVERGENTE', 'REVISAR', 'OK (Múltiplos)', 'REVISAR (Múltiplos)', 'N/A', 'N/A (Não Validado)', 'FALTA XML', 'FALTA NO SPED', 'SEM CNPJ NO XML']
            cols_show = [c for c in status_order if c in df_res.columns]
            df_res = df_res.reindex(columns=cols_show, fill_value=0) # Usa fill_value
            df_res.to_excel(writer, sheet_name='Resumo_Status', header=True)
            ws_res = writer.sheets['Resumo_Status']
            for cn, val in enumerate(df_res.reset_index().columns.values): ws_res.write(0, cn, val, header_format)
            ws_res.set_column('A:A', 25); ws_res.set_column('B:K', 15); ws_res.freeze_panes(1, 0)
        elif not df_recon.empty:
             logging.info("Pulando geração da aba 'Resumo_Status'.")
        else:
             logging.warning("Não foi possível gerar 'Resumo_Status', dados de reconciliação vazios.")


        # Finalização
        total_problemas = 0
        if 'STATUS_GERAL' in df_recon.columns:
            total_problemas = df_recon['STATUS_GERAL'].apply(lambda x: isinstance(x, str) and x != 'OK' and not x.startswith('N/A')).sum()

        writer.close()
        logging.info("Relatório Excel (Indústrias) gerado com sucesso.")
        window.write_event_value('-THREAD_DONE-', (caminho_saida, int(total_problemas)))

    except FileNotFoundError as fnf_e:
        logging.error(f"Erro: Arquivo/pasta não encontrado: {fnf_e}")
        window.write_event_value('-THREAD_ERROR-', f"Arquivo/Pasta não encontrado: {fnf_e}")
    except NotADirectoryError as nde_e:
        logging.error(f"Erro: Caminho XMLs inválido: {nde_e}")
        window.write_event_value('-THREAD_ERROR-', f"Caminho XMLs inválido: {nde_e}")
    except ValueError as val_e:
        logging.error(f"Erro de validação: {val_e}")
        window.write_event_value('-THREAD_ERROR-', f"Erro nos dados/regras: {val_e}")
    except ImportError as imp_e:
         logging.error(f"Erro de importação: {imp_e}")
         window.write_event_value('-THREAD_ERROR-', f"Dependência faltando: {imp_e}")
    except Exception as e:
        logging.exception("Falha crítica na análise (Indústrias).")
        error_msg = f"{type(e).__name__}: {e}"
        window.write_event_value('-THREAD_ERROR-', error_msg)
    finally:
        if writer is not None and not writer.closed:
             try: writer.close()
             except Exception as close_e: logging.error(f"Erro ao fechar ExcelWriter: {close_e}")
        df_itens_global = None 