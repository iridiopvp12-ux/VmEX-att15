import logging
import time
import FreeSimpleGUI as sg
from pathlib import Path
from typing import Optional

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
