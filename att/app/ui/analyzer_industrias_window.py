# att/app/ui/analyzer_industrias_window.py (MODIFICADO - Ocultar/Mostrar Regras Acum.)

import FreeSimpleGUI as sg
import threading
import subprocess
import os
import sys
import logging
from pathlib import Path
from typing import List, Optional, Tuple, Dict
import traceback

from app.config import ConfigLoader

try:
    from app.fiscal_logic_industrias import (
        setup_logging,
        executar_analise_completa as executar_analise_industrias
    )
    # Importante: fiscal_logic_industrias.py precisará lidar com caminho_regras=None
except ImportError:
    sg.popup_error("Erro Crítico: Módulo 'fiscal_logic_industrias.py' não encontrado.", title="Erro")
    def setup_logging(*args, **kwargs): return None
    def executar_analise_industrias(*args, **kwargs): print("ERRO: executar_analise_industrias não encontrado")

class AnalyzerIndustriasWindow:
    """Encapsula a janela do Analisador Fiscal (Indústrias) com seleção de campos em abas."""

    def __init__(self, config: ConfigLoader, username: str, permissions: List[str]):
        print("[DEBUG] Inicializando AnalyzerIndustriasWindow...")
        self.config = config
        self.username = username
        self.permissions = permissions
        self.window: sg.Window | None = None
        self.report_path: Optional[Path] = None
        self.log_filename: Optional[Path] = None
        self.opcoes_aba_validacoes = { # ... (definições de opções - sem alteração) ...
             '-CHECK_CFOP-': 'Validar CFOP (SPED x XML)',
             '-CHECK_VALORES-': 'Validar Valores Totais (SPED x XML)',
             '-CHECK_IMPOSTOS-': 'Validar Impostos (ICMS, IPI, ST, FCP)',
             '-CHECK_PISCOFINS-': 'Calcular/Validar PIS/COFINS',
        }
        self.opcoes_aba_regras = {
             '-CHECK_ACUMULADOR-': 'Aplicar Regras de Acumulador', # Ligado ao checkbox principal Acum.
             '-CHECK_REGRAS_NCM-': 'Aplicar Regras Detalhadas (NCM)', # Ligado ao checkbox principal NCM
             '-CHECK_REGRA_INDUSTRIA_X-': 'Verificar Regra Específica Indústria X',
        }
        self.opcoes_aba_relatorio = {
             '-RELAT_GERAL-': 'Incluir Aba Geral (Conciliação)',
             '-RELAT_ITENS-': 'Incluir Aba Detalhada (Itens XML)',
             '-RELAT_ALIQUOTA-': 'Incluir Aba Alíquotas (Itens + Regras NCM)',
             '-RELAT_RESUMO-': 'Incluir Aba Resumo Status',
        }
        self.todas_opcoes_analise = {**self.opcoes_aba_validacoes, **self.opcoes_aba_regras, **self.opcoes_aba_relatorio}

    def _build_layout(self) -> List[List[sg.Element]]:
        """Cria o layout da janela com campos opcionais."""
        # ... (definições de fontes, cores, etc. - sem alteração) ...
        font_family = self.config.font_family
        font_normal = (font_family, 10)
        font_titulo_frame = (font_family, 11, 'bold')
        font_titulo_janela = (font_family, 20, 'bold')
        font_subtitulo_janela = (font_family, 10)
        btn_main = self.config.btn_colors.get('main', {})
        btn_exit = self.config.btn_colors.get('exit', {})
        theme_def = self.config.theme_definition or {}
        INPUT_BG_COLOR = theme_def.get('INPUT', '#2C2C2C')
        TEXT_COLOR = theme_def.get('TEXT', '#E0E0E0')
        BG_COLOR = theme_def.get('BACKGROUND', '#1E1E1E')
        FRAME_TITLE_COLOR = TEXT_COLOR
        TAB_BACKGROUND_COLOR = INPUT_BG_COLOR
        SEPARATOR_COLOR = theme_def.get('INPUT', '#4A5568')

        # --- Linhas de Input Opcionais ---
        linha_regras_acum = [
             sg.Text('Arquivo de Regras (Acum.):', size=(22, 1), justification='right', font=font_normal, background_color=INPUT_BG_COLOR, text_color=TEXT_COLOR),
             sg.Input(key='-REGRAS_FILE-', readonly=True, enable_events=True, font=font_normal, expand_x=True, disabled=True), # Começa desabilitado
             sg.FileBrowse('📁 Procurar', file_types=(("CSV/Excel", "*.csv;*.xlsx;*.xls"),), font=font_normal, tooltip='Selecione as regras CNPJ/CFOP x Acumulador', disabled=True, key='-BROWSE_REGRAS_ACUM-') # Começa desabilitado
        ]
        linha_regras_detalhadas = [
             sg.Text('Regras Detalhadas (NCM):', size=(22, 1), justification='right', font=font_normal, background_color=INPUT_BG_COLOR, text_color=TEXT_COLOR),
             sg.Input(key='-REGRAS_DETALHADAS-', readonly=True, enable_events=True, disabled=True, font=font_normal, expand_x=True),
             sg.FileBrowse('📁 Procurar', file_types=(("Excel", "*.xlsx;*.xls"),), font=font_normal, tooltip='(Opcional) Selecione o arquivo .xlsx/.xls com as regras de NCM (Planilha1)', disabled=True, key='-BROWSE_DETALHES-')
        ]
        # --- Fim Linhas Opcionais ---

        # --- Seção Inputs (Layout Principal) ---
        input_section_layout = [
            # SPED e XML (Sempre visíveis)
            [sg.Text('Arquivo SPED Fiscal:', size=(22, 1), justification='right', font=font_normal, background_color=INPUT_BG_COLOR, text_color=TEXT_COLOR),
             sg.Input(key='-SPED_FILE-', readonly=True, enable_events=True, font=font_normal, expand_x=True),
             sg.FileBrowse('Procurar SPED', file_types=(("Arquivos de Texto", "*.txt"),), font=font_normal, tooltip='Selecione o arquivo SPED .txt')],
            [sg.Text('Pasta com os XMLs:', size=(22, 1), justification='right', font=font_normal, background_color=INPUT_BG_COLOR, text_color=TEXT_COLOR),
             sg.Input(key='-XML_FOLDER-', readonly=True, enable_events=True, font=font_normal, expand_x=True),
             sg.FolderBrowse('📁 Procurar', font=font_normal, tooltip='Selecione a pasta com os XMLs')],

            # Checkbox e Linha Regras Acumulador (Opcional)
            [sg.Checkbox('Usar Arquivo de Regras (Acum.)?', key='-TOGGLE_REGRAS_ACUM-', default=False, enable_events=True, background_color=INPUT_BG_COLOR, text_color=TEXT_COLOR, pad=((10,0),(10,0)), font=font_normal)],
            [sg.Column([linha_regras_acum], key='-LINHA_REGRAS_ACUM-', visible=False, background_color=INPUT_BG_COLOR, pad=(0,0), expand_x=True)], # Começa invisível

            # Checkbox e Linha Regras NCM (Opcional)
            [sg.Checkbox('Usar Regras Detalhadas (NCM)?', key='-TOGGLE_DETALHES-', default=False, enable_events=True, background_color=INPUT_BG_COLOR, text_color=TEXT_COLOR, pad=((10,0),(5,0)), font=font_normal)],
            [sg.Column([linha_regras_detalhadas], key='-LINHA_DETALHES-', visible=False, background_color=INPUT_BG_COLOR, pad=(0,0), expand_x=True)] # Começa invisível
        ]
        # --- Fim Seção Inputs ---

        # --- Seção de Abas com Checkboxes (sem alteração) ---
        def criar_coluna_checkboxes(opcoes: Dict[str, str]) -> List[List[sg.Checkbox]]:
            col = []
            for key, text in opcoes.items():
                 # NCM e Acumulador são desabilitados/habilitados pelos toggles principais
                 is_ncm_check = (key == '-CHECK_REGRAS_NCM-')
                 is_acum_check = (key == '-CHECK_ACUMULADOR-')
                 checkbox = sg.Checkbox(text, key=key, default=True,
                                        background_color=TAB_BACKGROUND_COLOR, text_color=TEXT_COLOR, font=font_normal,
                                        disabled=(is_ncm_check or is_acum_check), # Começam desabilitados
                                        enable_events=(is_ncm_check or is_acum_check), # Eventos para sincronizar
                                        pad=((5,5),(2,2)))
                 col.append([checkbox])
            return col
        tab_validacoes_layout = criar_coluna_checkboxes(self.opcoes_aba_validacoes)
        tab_regras_layout = criar_coluna_checkboxes(self.opcoes_aba_regras)
        tab_relatorio_layout = criar_coluna_checkboxes(self.opcoes_aba_relatorio)
        tab_group_layout = sg.TabGroup([
            [sg.Tab('Validações', tab_validacoes_layout, key='-TAB_VALID-', background_color=TAB_BACKGROUND_COLOR)],
            [sg.Tab('Regras', tab_regras_layout, key='-TAB_REGRAS-', background_color=TAB_BACKGROUND_COLOR)],
            [sg.Tab('Relatório', tab_relatorio_layout, key='-TAB_RELAT-', background_color=TAB_BACKGROUND_COLOR)],
        ], key='-TABGROUP-', tab_background_color=INPUT_BG_COLOR, selected_background_color=TAB_BACKGROUND_COLOR, selected_title_color=TEXT_COLOR, tab_location='top', border_width=0, expand_x=True)
        analysis_options_frame = sg.Frame('Opções de Análise', [[tab_group_layout]], font=font_titulo_frame, background_color=INPUT_BG_COLOR, title_color=FRAME_TITLE_COLOR, expand_x=True, pad=((0,0),(5,5)), border_width=0)
        # --- Fim Seção Abas ---

        # Rodapé (sem alteração)
        botoes_rodape = [
            sg.Button('✅ Abrir Relatório', key='-OPEN_REPORT-', font=(font_family, 11), button_color=btn_main.get('normal', '#007ACC'), mouseover_colors=btn_main.get('hover', '#0099FF'), disabled_button_color=('#FAFAFA', btn_main.get('disabled', '#4A4A4A')), visible=False, disabled=True, pad=((5,5),(5,5))),
            sg.Push(background_color=BG_COLOR),
            sg.Button('❌ Voltar', key='-SAIR-', font=(font_family, 11), button_color=btn_exit.get('normal', '#6C757D'), mouseover_colors=btn_exit.get('hover', '#868E96'), pad=((5,5),(5,5)))
        ]

        # Layout Final (sem alteração significativa na estrutura, só nos conteúdos acima)
        layout = [
            [sg.Text('Analisador Fiscal Indústrias', font=font_titulo_janela, justification='center', expand_x=True, pad=((0,0),(10,0)), background_color=BG_COLOR, text_color=TEXT_COLOR)],
            [sg.Text('Conciliação de SPED Fiscal vs. XMLs (Foco Indústria)', font=font_subtitulo_janela, justification='center', expand_x=True, background_color=BG_COLOR, text_color=TEXT_COLOR, pad=((0,0),(0,10)))],
            [sg.HorizontalSeparator(color=SEPARATOR_COLOR)],
            [sg.Frame('Arquivos de Entrada', input_section_layout, font=font_titulo_frame, background_color=INPUT_BG_COLOR, title_color=FRAME_TITLE_COLOR, expand_x=True, border_width=0, pad=(10,5))],
            [analysis_options_frame],
            [sg.Button('▶ INICIAR ANÁLISE INDÚSTRIA', key='-START-', font=(font_family, 14, 'bold'), size=(35, 2), button_color=btn_main.get('normal', '#007ACC'), mouseover_colors=btn_main.get('hover', '#0099FF'), disabled_button_color=('#FAFAFA', btn_main.get('disabled', '#4A4A4A')), disabled=True, pad=((0,0),(10,5)))],
            [sg.Multiline(size=(90, 6), key='-OUTPUT-', background_color='#212121', text_color='#E0E0E0', disabled=True, autoscroll=True, reroute_stdout=True, reroute_stderr=True, font=(font_family, 9), expand_x=True)],
            [sg.ProgressBar(100, orientation='h', size=(60, 18), key='-PROGRESS_BAR-', expand_x=True)],
            [sg.Graph((20,20), (0,0), (20,20), key='-STATUS_DOT-', background_color=BG_COLOR), sg.Text('Status: Aguardando arquivos...', key='-STATUS_TEXT-', font=font_normal, expand_x=True, background_color=BG_COLOR, text_color=TEXT_COLOR, pad=((0,0),(0,5)))],
            [sg.HorizontalSeparator(color=SEPARATOR_COLOR, pad=((0,0),(5,0)))],
            botoes_rodape
        ]
        return layout

    def _open_report(self) -> None: # (Sem alterações)
        if self.report_path and self.report_path.exists():
            try:
                if sys.platform == "win32": os.startfile(str(self.report_path.resolve()))
                elif sys.platform == "darwin": subprocess.run(['open', str(self.report_path.resolve())], check=True)
                else: subprocess.run(['xdg-open', str(self.report_path.resolve())], check=True)
            except Exception as e: sg.popup_error(f"Não foi possível abrir o relatório automaticamente.\nErro: {e}\n\nCaminho: {self.report_path.resolve()}", title="Erro")
        else: sg.popup_error("Arquivo de relatório não encontrado.", title="Erro")

    def run(self) -> None:
        """Exibe a janela e gerencia seu loop de eventos."""
        print("[DEBUG] AnalyzerIndustriasWindow run() iniciado.")
        layout = self._build_layout()
        try:
            # Deixa o PySimpleGUI calcular a altura
            self.window = sg.Window('Massucatti - Analisador Indústrias', layout, # size removido
                                     finalize=True, element_justification='center', modal=True,
                                     resizable=True,
                                     icon=self.config.app_icon_path)
            print("[DEBUG] AnalyzerIndustriasWindow criada.")
        except Exception as e:
             print(f"[ERROR] Erro ao criar AnalyzerIndustriasWindow: {e}")
             sg.popup_error(f"Erro ao criar janela: {e}", title="Erro")
             return

        # ... (setup de logging e status dot - sem alteração) ...
        try:
            status_dot = self.window['-STATUS_DOT-']
            status_dot_id = status_dot.draw_circle((10,10), 8, fill_color='#5A5A5A', line_color='#5A5A5A')
            log_user_suffix = f"{self.username}_industrias"
            self.log_filename = setup_logging(self.config.base_path, self.window['-OUTPUT-'], log_user_suffix)
        except Exception as log_e:
            print(f"[ERROR] Erro durante setup_logging: {log_e}")
            sg.popup_error(f"Erro ao configurar o logging:\n{log_e}", title="Erro de Log")

        required_permission = 'run_analysis_industrias'
        if required_permission not in self.permissions:
             # ... (código de permissão negada - sem alteração) ...
            self.window['-START-'].update(disabled=True, text="PERMISSÃO NEGADA")
            self.window['-STATUS_TEXT-'].update('Status: Sem permissão para executar esta análise.')
            if 'status_dot_id' in locals(): status_dot.delete_figure(status_dot_id)
            status_dot_id = status_dot.draw_circle((10,10), 8, fill_color='#E74C3C', line_color='#E74C3C')


        # --- Função Auxiliar para Habilitar/Desabilitar START ---
        def _update_start_button_state(current_values):
            if required_permission not in self.permissions: return # Sai se não tem permissão

            # Arquivos base obrigatórios
            sped_ok = current_values.get('-SPED_FILE-')
            xml_ok = current_values.get('-XML_FOLDER-')

            # Verifica Regras Acumulador (se visível, precisa ter valor)
            regras_acum_visivel = current_values.get('-TOGGLE_REGRAS_ACUM-', False)
            regras_acum_ok = (not regras_acum_visivel) or (regras_acum_visivel and current_values.get('-REGRAS_FILE-'))

            # Verifica Regras Detalhadas (se visível, precisa ter valor)
            detalhes_visiveis = current_values.get('-TOGGLE_DETALHES-', False)
            detalhes_ok = (not detalhes_visiveis) or (detalhes_visiveis and current_values.get('-REGRAS_DETALHADAS-'))

            pode_iniciar = sped_ok and xml_ok and regras_acum_ok and detalhes_ok
            self.window['-START-'].update(disabled=not pode_iniciar)
        # --- Fim Função Auxiliar ---

        while True: # Loop de eventos
            try:
                 event, values = self.window.read()
            except Exception as e:
                 print(f"Erro no loop da AnalyzerIndustriasWindow: {e}")
                 break

            if event == sg.WIN_CLOSED or event == '-SAIR-': break

            # --- Atualiza Estado do Botão START em qualquer evento relevante ---
            if event in ('-SPED_FILE-', '-XML_FOLDER-', '-REGRAS_FILE-', '-REGRAS_DETALHADAS-',
                         '-TOGGLE_DETALHES-', '-TOGGLE_REGRAS_ACUM-'):
                _update_start_button_state(values)

            # --- Lógica para Mostrar/Ocultar Linha Regras Acumulador ---
            if event == '-TOGGLE_REGRAS_ACUM-':
                visivel = values['-TOGGLE_REGRAS_ACUM-']
                self.window['-LINHA_REGRAS_ACUM-'].update(visible=visivel)
                self.window['-REGRAS_FILE-'].update(disabled=not visivel, value='') # Limpa ao ocultar/desabilitar
                self.window['-BROWSE_REGRAS_ACUM-'].update(disabled=not visivel)
                # Sincroniza checkbox na aba
                self.window['-CHECK_ACUMULADOR-'].update(disabled=not visivel)
                if not visivel: self.window['-CHECK_ACUMULADOR-'].update(value=False)
                _update_start_button_state(values) # Reavalia START

            # Sincroniza toggle principal se checkbox da aba for clicado (quando habilitado)
            if event == '-CHECK_ACUMULADOR-' and not self.window['-CHECK_ACUMULADOR-'].Disabled:
                if not values.get('-TOGGLE_REGRAS_ACUM-'): # Se o principal não estava marcado
                     self.window['-CHECK_ACUMULADOR-'].update(value=False) # Desmarca o da aba

            # --- Lógica para Mostrar/Ocultar Linha Regras Detalhadas (NCM) ---
            if event == '-TOGGLE_DETALHES-':
                visivel = values['-TOGGLE_DETALHES-']
                self.window['-LINHA_DETALHES-'].update(visible=visivel)
                self.window['-REGRAS_DETALHADAS-'].update(disabled=not visivel, value='')
                self.window['-BROWSE_DETALHES-'].update(disabled=not visivel)
                # Sincroniza checkbox na aba
                self.window['-CHECK_REGRAS_NCM-'].update(disabled=not visivel)
                if not visivel: self.window['-CHECK_REGRAS_NCM-'].update(value=False)
                _update_start_button_state(values) # Reavalia START

            # Sincroniza toggle principal se checkbox da aba for clicado
            if event == '-CHECK_REGRAS_NCM-' and not self.window['-CHECK_REGRAS_NCM-'].Disabled:
                if not values.get('-TOGGLE_DETALHES-'):
                     self.window['-CHECK_REGRAS_NCM-'].update(value=False)


            if event == '-START-':
                # ... (setup do log, UI updates - igual antes) ...
                try: self.log_filename = setup_logging(self.config.base_path, self.window['-OUTPUT-'], log_user_suffix)
                except Exception as log_e: print(f"[ERROR] Erro log START: {log_e}"); self.log_filename = None
                self.window['-OUTPUT-'].update(''); self.window['-START-'].update(disabled=True); self.window['-OPEN_REPORT-'].update(visible=False, disabled=True)
                if 'status_dot_id' in locals(): status_dot.delete_figure(status_dot_id)
                status_dot_id = status_dot.draw_circle((10,10), 8, fill_color='#F1C40F', line_color='#F1C40F')
                self.window['-STATUS_TEXT-'].update('Status: Iniciando análise (Indústrias)...'); self.window['-PROGRESS_BAR-'].update(0, 100)

                # Coleta opções selecionadas (igual antes)
                opcoes_selecionadas: Dict[str, bool] = {k: values.get(k, False) for k in self.todas_opcoes_analise.keys()}
                print(f"[DEBUG] Opções de análise selecionadas: {opcoes_selecionadas}")

                # --- Valida caminhos e inicia thread ---
                try:
                    # Só pega os paths se os toggles correspondentes estiverem marcados
                    sped_path = Path(values['-SPED_FILE-'])
                    xml_path = Path(values['-XML_FOLDER-'])
                    regras_path = Path(values['-REGRAS_FILE-']) if values.get('-TOGGLE_REGRAS_ACUM-') else None
                    regras_detalhadas_path = Path(values['-REGRAS_DETALHADAS-']) if values.get('-TOGGLE_DETALHES-') and values.get('-REGRAS_DETALHADAS-') else None

                    # Validações de existência
                    if not sped_path.is_file(): raise FileNotFoundError(f"SPED: {sped_path}")
                    if not xml_path.is_dir(): raise NotADirectoryError(f"XMLs: {xml_path}")
                    # Valida regras apenas se o toggle estiver marcado
                    if values.get('-TOGGLE_REGRAS_ACUM-') and (regras_path is None or not regras_path.is_file()): raise FileNotFoundError(f"Regras Acum.: {regras_path or 'Não selecionado'}")
                    if values.get('-TOGGLE_DETALHES-') and (regras_detalhadas_path is None or not regras_detalhadas_path.is_file()): raise FileNotFoundError(f"Regras Det.: {regras_detalhadas_path or 'Não selecionado'}")

                    print("[DEBUG] Iniciando thread para executar_analise_industrias...")
                    threading.Thread(target=executar_analise_industrias,
                                     args=(sped_path, xml_path, regras_path, # Passa None se não usar
                                           self.window, self.username,
                                           self.config.cfop_sem_credito_icms, self.config.cfop_sem_credito_ipi,
                                           self.config.tolerancia_valor,
                                           regras_detalhadas_path, # Passa None se não usar
                                           opcoes_selecionadas),
                                     daemon=True).start()
                except (FileNotFoundError, NotADirectoryError, TypeError, Exception) as path_e:
                     # ... (tratamento de erro de path - igual antes) ...
                     print(f"[ERROR] Erro ao validar caminhos: {path_e}")
                     sg.popup_error(f"Erro ao validar os caminhos:\n{path_e}", title="Erro de Arquivo")
                     if required_permission in self.permissions: self.window['-START-'].update(disabled=False) # Permite tentar corrigir
                     if 'status_dot_id' in locals(): status_dot.delete_figure(status_dot_id)
                     status_dot_id = status_dot.draw_circle((10,10), 8, fill_color='#E74C3C', line_color='#E74C3C')
                     self.window['-STATUS_TEXT-'].update('Status: Erro nos caminhos!')

            # --- Lógica de -PROGRESS_UPDATE-, -XML_PARSE_ERROR-, -THREAD_DONE-, -THREAD_ERROR-, -OPEN_REPORT- ---
            # (Sem alterações funcionais, apenas verificações de `self.window` antes de `update`)
            if event == '-PROGRESS_UPDATE-':
                progress_data: Optional[Tuple[int, int]] = values.get(event)
                if progress_data and self.window:
                    max_val = progress_data[1] if progress_data[1] > 0 else 100; current_val = progress_data[0]
                    self.window['-PROGRESS_BAR-'].update(current_count=current_val, max=max_val)
                    if max_val > 0 : percent = int((current_val / max_val) * 100); self.window['-STATUS_TEXT-'].update(f'Status: Processando XMLs (Indústrias)... ({percent}%)')
            if event == '-XML_PARSE_ERROR-': sg.popup_warning(f"XML mal formatado ignorado:\n{values.get(event, 'N/A')}", title="Aviso")
            if event == '-THREAD_DONE-':
                result_data: Tuple[Optional[Path], int] = values.get(event, (None, 0))
                self.report_path, total_problemas = (result_data[0], result_data[1]) if result_data[0] else (None, -1)
                status_msg = "Concluído (sem relatório)" if self.report_path is None else (f'Concluído! ({total_problemas} inconsistências)' if total_problemas > 0 else 'Concluído! Sem inconsistências.')
                if 'status_dot_id' in locals() and self.window: status_dot.delete_figure(status_dot_id)
                if self.window: status_dot_id = status_dot.draw_circle((10,10), 8, fill_color='#2ECC71', line_color='#2ECC71')
                if self.window: self.window['-STATUS_TEXT-'].update(f'Status: {status_msg} (Indústrias)')
                if self.window: self.window['-OPEN_REPORT-'].update(visible=True, disabled=(self.report_path is None))
                if self.window: _update_start_button_state(values) # Reavalia START
                sg.popup_ok('Análise (Indústrias) concluída!', title="Sucesso")
            if event == '-THREAD_ERROR-':
                error_message = values.get(event, "Erro desconhecido na thread")
                if 'status_dot_id' in locals() and self.window: status_dot.delete_figure(status_dot_id)
                if self.window: status_dot_id = status_dot.draw_circle((10,10), 8, fill_color='#E74C3C', line_color='#E74C3C')
                if self.window: self.window['-STATUS_TEXT-'].update('Status: ERRO NA ANÁLISE (Indústrias)!')
                log_msg_display = f"Consulte o log: {self.log_filename}" if self.log_filename else "Log não disponível."
                sg.popup_error(f"A análise (Indústrias) falhou.\n\nDetalhe: {error_message}\n\n{log_msg_display}", title="Erro na Análise")
                if self.window: _update_start_button_state(values) # Reavalia START

            if event == '-OPEN_REPORT-':
                self._open_report()

        print("[DEBUG] Fechando AnalyzerIndustriasWindow.")
        if self.window:
            self.window.close()
        self.window = None