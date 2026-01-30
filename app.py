import base64
import csv
import json
import os
import sys

# HiDPI fix for Windows (чтобы интерфейс не был мыльным)
try:
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass
import queue
import threading
import time
import webbrowser
import subprocess
import mimetypes
from dataclasses import dataclass, asdict
from datetime import datetime
from email.message import EmailMessage
from tkinter import Tk, Toplevel, StringVar, Text, END, filedialog, messagebox, Menu, BooleanVar
from tkinter import ttk
from typing import List, Dict, Set, Tuple, Optional, Any
from pathlib import Path
import traceback
import re

from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

SCOPES = ["https://www.googleapis.com/auth/gmail.send", "https://www.googleapis.com/auth/gmail.metadata"]

TUTORIAL_TEXT = """\
Tutorial: как пользоваться Gmail Mass Sender Pro

Что делает программа
— Берёт список email’ов из CSV/Excel
— Подставляет текст письма из шаблона
— Отправляет письма через ваш Gmail (Gmail API)
— Запоминает, кому уже отправляли, чтобы не слать повторно

Быстрый старт (5 шагов)

1) Авторизация Gmail (делается один раз)
При первом запуске программа откроет браузер и попросит войти в Google.
После успешного входа появится файл token.json — это “ключ”, чтобы не логиниться каждый раз.

2) Подготовьте список получателей
Нужен CSV/Excel, где есть колонка с email (например: email, Email, mail).
Важно: в одной ячейке должен быть один email (без “;” и без “Имя <...>”).

3) Выберите файл и поле email
— Загрузите CSV/Excel
— Выберите правильную колонку в поле “Поле email” (или аналогичном)

4) Настройте письмо
— Тема
— Текст письма (можно как шаблон)
— При необходимости добавьте вложения (PDF/файлы)

5) Отправка
Нажмите “Отправить”. Внизу будет прогресс вида: Отправлено: X/Y.
После завершения создаётся лог-файл в папке logs.

Где хранятся файлы программы

Windows
Обычно рядом с программой (или в AppData, если так настроено):
— token.json   (авторизация)
— sent.json    (история: кому отправили)
— logs/        (логи отправок)
— templates/   (шаблоны, если есть)
— backups/     (резервные копии)

macOS (важно)
На Mac данные хранятся здесь:
~/Library/Application Support/GmailJobSender/

Почему иногда “Отправлено: 0/0”
Это значит: программа не нашла ни одного адреса для отправки. Чаще всего причины:

1) Уже отправляли раньше
Адреса есть в sent.json, поэтому программа пропускает их.
Решение: Инструменты → Очистить историю отправок (или удалить sent.json).

2) Выбрана не та колонка email
Решение: выберите правильное поле с email.

3) Включена валидация email и формат неправильный
Например: “hr@site.com; hr2@site.com” или “Имя <hr@site.com>”.
Решение: привести колонку к чистому виду или отключить валидацию.

Где смотреть ошибки отправки
После каждой рассылки создаётся файл:
logs/send_log_YYYYMMDD_HHMMSS.csv
В нём видно, кому отправлено и какая ошибка была (если была).

Частые ошибки и решения

• invalid_grant / Token expired
Удалите token.json и пройдите авторизацию заново.

• Daily user sending quota exceeded
Gmail ограничивает количество отправок в сутки — попробуйте позже или уменьшите объём рассылки.

• Письма попадают в “Спам”
Не отправляйте слишком много писем сразу, избегайте “спамных” слов, добавьте подпись, тестируйте на 1–3 адресах.

Рекомендация
Перед массовой рассылкой сделайте тест на свои 1–3 адреса.
"""

STATE_FILE_DEFAULT = "sent.json"

# ---------------------------
# Paths (работает и в .exe / .app)
# ---------------------------
def user_data_dir() -> str:
    """
    Папка для данных пользователя (куда можно безопасно писать).
    - Windows: %APPDATA%/GmailJobSender
    - macOS: ~/Library/Application Support/GmailJobSender
    - Linux: $XDG_DATA_HOME/gmail_job_sender (или ~/.local/share/gmail_job_sender)
    """
    home = Path.home()
    if sys.platform == "darwin":
        base = home / "Library" / "Application Support" / "GmailJobSender"
    elif os.name == "nt":
        base = Path(os.environ.get("APPDATA", str(home / "AppData" / "Roaming"))) / "GmailJobSender"
    else:
        base = Path(os.environ.get("XDG_DATA_HOME", str(home / ".local" / "share"))) / "gmail_job_sender"
    base.mkdir(parents=True, exist_ok=True)
    return str(base)

def app_base_dir() -> str:
    """
    Папка для сохранения данных (token/config/logs).
    Если сборка (PyInstaller) лежит в месте без прав на запись (например, /Applications на macOS),
    используем user_data_dir().
    """
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        try:
            if os.access(str(exe_dir), os.W_OK):
                return str(exe_dir)
        except Exception:
            pass
        return user_data_dir()
    return os.path.abspath(os.path.dirname(__file__))

APP_BASE_DIR = app_base_dir()

def data_path(relative_path: str) -> str:
    """Файлы, которые должны сохраняться (token/config/logs) — рядом с .exe/app.py."""
    return os.path.join(APP_BASE_DIR, relative_path)

def resource_path(relative_path: str) -> str:
    """Ресурсы внутри PyInstaller (если будешь добавлять иконки/шаблоны в сборку)."""
    try:
        base_path = sys._MEIPASS  # type: ignore[attr-defined]
    except Exception:
        base_path = APP_BASE_DIR
    return os.path.join(base_path, relative_path)

# Файлы и директории
TOKEN_FILE = data_path("token.json")
LOGS_DIR = data_path("logs")
TEMPLATES_DIR = data_path("templates")
BACKUPS_DIR = data_path("backups")
CREDENTIALS_FILE = data_path("credentials.json")
CONFIG_FILE = data_path("config.json")
MAX_ATTACHMENT_SIZE = 25 * 1024 * 1024  # 25 MB


@dataclass
class EmailConfig:
    """Конфигурация для отправки email"""
    from_name: str = "Yrys"
    reply_to: str = ""  # Куда будут приходить ответы (Reply-To)
    subject_template: str = "Отклик на {role} — {company}"
    body_template: str = """Здравствуйте!

Хочу откликнуться на позицию: {role} (город: {city}).
Прикрепляю резюме в PDF.

С уважением,
Yrys
"""
    delay_seconds: float = 3.0
    max_per_run: int = 80
    state_file: str = STATE_FILE_DEFAULT
    email_field: str = "email"
    retry_attempts: int = 3
    retry_delay: float = 5.0
    auto_save_logs: bool = True
    validate_emails: bool = True
    cc_emails: str = ""
    bcc_emails: str = ""


class EmailValidator:
    """Валидатор email адресов"""
    
    @staticmethod
    def is_valid_email(email: str) -> bool:
        """Проверяет валидность email адреса"""
        if not email:
            return False
        
        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        return bool(re.match(pattern, email))
    
    @staticmethod
    def normalize_email(email: str) -> str:
        """Нормализует email адрес (приводит к нижнему регистру, убирает пробелы)"""
        return email.strip().lower()


class AttachmentManager:
    """Менеджер вложений"""
    
    def __init__(self):
        self.attachments: List[str] = []
        self.total_size: int = 0
        
    def add_attachment(self, path: str) -> bool:
        """Добавляет вложение с проверкой размера"""
        try:
            if not os.path.exists(path):
                return False
                
            file_size = os.path.getsize(path)
            if self.total_size + file_size > MAX_ATTACHMENT_SIZE:
                return False
                
            self.attachments.append(path)
            self.total_size += file_size
            return True
        except Exception:
            return False
    
    def clear(self):
        """Очищает список вложений"""
        self.attachments.clear()
        self.total_size = 0
    
    def get_size_mb(self) -> float:
        """Возвращает суммарный размер вложений в MB"""
        return self.total_size / 1024 / 1024
    
    def validate_attachments(self) -> Tuple[bool, str]:
        """Проверяет вложения на корректность"""
        if not self.attachments:
            return True, "Нет вложений"  # Это не ошибка, просто нет вложений
            
        for path in self.attachments:
            if not os.path.exists(path):
                return False, f"Файл не найден: {os.path.basename(path)}"
                
            if os.path.getsize(path) == 0:
                return False, f"Пустой файл: {os.path.basename(path)}"
                
        return True, "OK"


class CSVManager:
    """Менеджер для работы с CSV файлами"""
    
    def __init__(self):
        self.file_path: str = ""
        self.data: List[Dict[str, str]] = []
        self.fieldnames: List[str] = []
        
    def load(self, path: str) -> Tuple[bool, str, int]:
        """Загружает CSV файл"""
        try:
            with open(path, 'r', encoding='utf-8-sig') as f:
                # Автодетектирование разделителя
                sample = f.read(1024)
                f.seek(0)
                
                sniffer = csv.Sniffer()
                delimiter = sniffer.sniff(sample).delimiter
                
                reader = csv.DictReader(f, delimiter=delimiter)
                self.fieldnames = [field.strip() for field in reader.fieldnames] if reader.fieldnames else []
                self.data = []
                
                for i, row in enumerate(reader, 1):
                    clean_row = {k.strip(): (v or "").strip() for k, v in row.items()}
                    # Добавляем номер строки для отладки
                    clean_row['_row_number'] = str(i)
                    self.data.append(clean_row)
                    
            self.file_path = path
            return True, f"Загружено {len(self.data)} строк, поля: {', '.join(self.fieldnames)}", len(self.data)
            
        except Exception as e:
            return False, f"Ошибка загрузки CSV: {str(e)}", 0
    
    def get_email_field_candidates(self) -> List[str]:
        """Возвращает список полей, похожих на email"""
        candidates = []
        email_like = ['email', 'e-mail', 'mail', 'почта', 'email_address']
        
        for field in self.fieldnames:
            field_lower = field.lower()
            for pattern in email_like:
                if pattern in field_lower:
                    candidates.append(field)
                    break
                    
        return candidates or self.fieldnames
    
    def get_preview(self, limit: int = 200) -> List[Dict[str, str]]:
        """Возвращает превью данных"""
        return self.data[:limit]


class StateManager:
    """Менеджер состояния отправленных писем"""
    
    def __init__(self, state_file: str):
        self.state_file = data_path(state_file)  # Используем data_path для правильного пути
        self.sent_emails: Set[str] = set()
        self.load()
        
    def load(self):
        """Загружает состояние из файла"""
        try:
            if os.path.exists(self.state_file):
                with open(self.state_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    if isinstance(data, dict):
                        # Новая структура с метаданными
                        self.sent_emails = set(data.get('sent_emails', []))
                    else:
                        # Старая структура (список)
                        self.sent_emails = set(data)
        except:
            self.sent_emails = set()
    
    def save(self):
        """Сохраняет состояние в файл"""
        try:
            data = {
                'sent_emails': list(self.sent_emails),
                'last_update': datetime.now().isoformat(),
                'total_sent': len(self.sent_emails)
            }
            
            # Создаем резервную копию старого файла
            if os.path.exists(self.state_file):
                backup_file = f"{self.state_file}.backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                import shutil
                shutil.copy2(self.state_file, backup_file)
            
            with open(self.state_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Ошибка сохранения состояния: {e}")
    
    def mark_sent(self, email: str):
        """Отмечает email как отправленный"""
        normalized = EmailValidator.normalize_email(email)
        self.sent_emails.add(normalized)
        self.save()
    
    def is_sent(self, email: str) -> bool:
        """Проверяет, был ли email уже отправлен"""
        if not email:
            return False
        normalized = EmailValidator.normalize_email(email)
        return normalized in self.sent_emails
    
    def clear(self):
        """Очищает историю отправленных писем"""
        self.sent_emails.clear()
        self.save()


class GmailService:
    """Сервис для работы с Gmail API"""
    
    def __init__(self):
        self.service = None
        self.email = ""
        
    def authenticate(self) -> Tuple[bool, str]:
        """Аутентификация в Gmail."""
        try:
            creds = None

            def _token_has_required_scopes(token_path: str) -> bool:
                try:
                    with open(token_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    token_scopes = set(data.get("scopes", []) or [])
                    required = set(SCOPES)
                    return required.issubset(token_scopes)
                except Exception:
                    return False

            # 1) Загружаем token.json (если он есть)
            if os.path.exists(TOKEN_FILE):
                if not _token_has_required_scopes(TOKEN_FILE):
                    try:
                        os.remove(TOKEN_FILE)
                    except Exception:
                        pass
                else:
                    creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)

            # 2) Если креды невалидны — обновляем/получаем заново
            if not creds or not creds.valid:
                # Пытаемся refresh
                if creds and creds.expired and creds.refresh_token:
                    try:
                        creds.refresh(Request())
                    except Exception as refresh_err:
                        err_text = str(refresh_err).lower()
                        if "invalid_scope" in err_text or "invalid_grant" in err_text:
                            try:
                                if os.path.exists(TOKEN_FILE):
                                    os.remove(TOKEN_FILE)
                            except Exception:
                                pass
                            creds = None
                        else:
                            raise

                # Полная OAuth авторизация
                if not creds or not creds.valid:
                    if not os.path.exists(CREDENTIALS_FILE):
                        return False, f"Не найден credentials.json: {CREDENTIALS_FILE}"
                    flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
                    creds = flow.run_local_server(port=0)

                # Сохраняем token.json
                with open(TOKEN_FILE, "w", encoding="utf-8") as f:
                    f.write(creds.to_json())

            self.service = build("gmail", "v1", credentials=creds)
            self.email = self._get_email()
            return True, f"Аутентификация успешна: {self.email}"

        except Exception as e:
            return False, f"Ошибка аутентификации: {str(e)}"

    def _get_email(self) -> str:
        """Получает email текущего пользователя"""
        if not self.service:
            return ""
        profile = self.service.users().getProfile(userId="me").execute()
        return profile.get("emailAddress", "")
    
    def build_message(self, from_email: str, from_name: str, to_email: str,
                      subject: str, body: str, attachments: List[str],
                      cc: str = "", bcc: str = "", reply_to: str = "") -> str:
        """Создает raw message для отправки"""
        msg = EmailMessage()
        msg["To"] = to_email
        msg["From"] = f"{from_name} <{from_email}>" if from_name else from_email
        msg["Subject"] = subject
        
        if cc:
            msg["Cc"] = cc
        if bcc:
            msg["Bcc"] = bcc
        if reply_to:
            msg["Reply-To"] = reply_to
        
        # Добавляем plain text и HTML версии
        msg.set_content(body)
        
        # Добавляем вложения
        total_size = 0
        for path in attachments:
            if not os.path.exists(path):
                continue
                
            file_size = os.path.getsize(path)
            total_size += file_size
            
            if total_size > MAX_ATTACHMENT_SIZE:
                raise ValueError(
                    f"Общий размер вложений превышает 25MB: {total_size/1024/1024:.1f}MB"
                )
            
            with open(path, "rb") as f:
                file_data = f.read()
            
            filename = os.path.basename(path)
            mime_type, encoding = mimetypes.guess_type(path)
            
            if mime_type is None:
                mime_type = "application/octet-stream"
            
            maintype, subtype = mime_type.split("/") if "/" in mime_type else (mime_type, "")
            
            msg.add_attachment(
                file_data,
                maintype=maintype,
                subtype=subtype,
                filename=filename
            )
        
        raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
        return raw
    
    def send_message(self, raw_message: str, max_retries: int = 3) -> Tuple[bool, str, Optional[str]]:
        """Отправляет сообщение с повторными попытками"""
        last_error = None
        
        for attempt in range(max_retries):
            try:
                message = self.service.users().messages().send(
                    userId="me",
                    body={"raw": raw_message}
                ).execute()
                
                message_id = message.get("id", "")
                return True, f"Сообщение отправлено (ID: {message_id})", message_id
                
            except HttpError as e:
                last_error = str(e)
                
                if e.resp.status in [429, 403]:  # Rate limit
                    wait_time = (attempt + 1) * 5  # Экспоненциальная задержка
                    time.sleep(wait_time)
                    continue
                elif e.resp.status >= 500:  # Server error
                    time.sleep(3)
                    continue
                else:
                    return False, f"Ошибка отправки: {last_error}", None
                    
            except Exception as e:
                last_error = str(e)
                time.sleep(2)
                continue
        
        return False, f"Не удалось отправить после {max_retries} попыток: {last_error}", None


class TemplateRenderer:
    """Рендерер шаблонов с защитой от отсутствующих полей"""
    
    @staticmethod
    def render(template: str, data: Dict[str, str]) -> str:
        """Рендерит шаблон с данными"""
        class SafeDict(dict):
            def __missing__(self, key):
                return f"{{{key}}}"
        
        # Экранируем фигурные скобки для безопасной замены
        safe_data = {k: str(v).replace('{', '{{').replace('}', '}}') 
                    for k, v in data.items()}
        
        try:
            return template.format_map(SafeDict(**safe_data))
        except Exception:
            return template


class Statistics:
    """Сбор статистики отправки"""
    
    def __init__(self):
        self.start_time: Optional[datetime] = None
        self.sent_count: int = 0
        self.error_count: int = 0
        self.total_count: int = 0
        
    def start(self, total: int):
        """Начинает сбор статистики"""
        self.start_time = datetime.now()
        self.total_count = total
        self.sent_count = 0
        self.error_count = 0
    
    def record_sent(self):
        """Записывает успешную отправку"""
        self.sent_count += 1
    
    def record_error(self):
        """Записывает ошибку"""
        self.error_count += 1
    
    def get_summary(self) -> Dict[str, Any]:
        """Возвращает сводную статистику"""
        if not self.start_time:
            return {}
        
        elapsed = datetime.now() - self.start_time
        success_rate = (self.sent_count / self.total_count * 100) if self.total_count > 0 else 0
        
        return {
            'total': self.total_count,
            'sent': self.sent_count,
            'errors': self.error_count,
            'success_rate': f"{success_rate:.1f}%",
            'elapsed_time': str(elapsed).split('.')[0],
            'emails_per_hour': (self.sent_count / elapsed.total_seconds() * 3600) if elapsed.total_seconds() > 0 else 0
        }


class App(Tk):
    def __init__(self):
        super().__init__()
        self.title("Gmail Mass Sender Pro")
        self.geometry("1200x800")
        
        # Создаем необходимые директории
        self._create_directories()
        
        # Инициализация компонентов
        self.email_config = EmailConfig()  # Переименовано с config на email_config
        self.gmail_service = GmailService()
        self.csv_manager = CSVManager()
        self.attachment_manager = AttachmentManager()
        self.state_manager = StateManager(self.email_config.state_file)  # Инициализируем сразу
        self.email_validator = EmailValidator()
        self.template_renderer = TemplateRenderer()
        self.statistics = Statistics()
        
        # Переменные UI
        self.from_name_var = StringVar(value=self.email_config.from_name)
        self.reply_to_var = StringVar(value=self.email_config.reply_to)
        self.subject_var = StringVar(value=self.email_config.subject_template)
        self.email_field_var = StringVar(value=self.email_config.email_field)
        self.delay_var = StringVar(value=str(self.email_config.delay_seconds))
        self.max_per_run_var = StringVar(value=str(self.email_config.max_per_run))
        self.cc_var = StringVar(value=self.email_config.cc_emails)
        self.bcc_var = StringVar(value=self.email_config.bcc_emails)
        self.validate_emails_var = BooleanVar(value=self.email_config.validate_emails)
        self.auto_save_var = BooleanVar(value=self.email_config.auto_save_logs)
        
        # Флаги состояния
        self.is_sending = False
        self.stop_requested = False
        self.queue = queue.Queue()
        
        # Создание UI
        self._setup_ui()
        
        # Загрузка конфигурации ПОСЛЕ создания UI
        self.load_config()
        
        # Создание меню и запуск обработки очереди
        self._setup_menu()
        self._pump_queue()
        
        # Центрирование окна
        self.center_window()
    
    def _create_directories(self):
        """Создает необходимые директории при запуске"""
        for directory in [LOGS_DIR, TEMPLATES_DIR, BACKUPS_DIR]:
            try:
                os.makedirs(directory, exist_ok=True)
            except Exception as e:
                print(f"Ошибка создания директории {directory}: {e}")
    
    def center_window(self):
        """Центрирует окно на экране"""
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        x = (self.winfo_screenwidth() // 2) - (width // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry(f'{width}x{height}+{x}+{y}')
    
    def _setup_menu(self):
        """Создает меню приложения"""
        menubar = Menu(self)
        self.config(menu=menubar)  # Исправлено: убрано super()
        
        # Меню Файл
        file_menu = Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Файл", menu=file_menu)
        file_menu.add_command(label="Загрузить конфигурацию", command=self.load_config_dialog)
        file_menu.add_command(label="Сохранить конфигурацию", command=self.save_config_dialog)
        file_menu.add_separator()
        file_menu.add_command(label="Сбросить авторизацию", command=self.reset_auth)
        file_menu.add_separator()
        file_menu.add_command(label="Экспорт лога...", command=self.export_log)
        file_menu.add_separator()
        file_menu.add_command(label="Выход", command=self.quit)
        
        # Меню Инструменты
        tools_menu = Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Инструменты", menu=tools_menu)
        tools_menu.add_command(label="Очистить историю отправок", command=self.clear_sent_history)
        tools_menu.add_command(label="Проверить вложения", command=self.validate_attachments)
        tools_menu.add_command(label="Тест соединения", command=self.test_connection)
        
        # Меню Помощь
        help_menu = Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Помощь", menu=help_menu)
        help_menu.add_command(label="Как пользоваться", command=self.show_tutorial)
        help_menu.add_command(label="Документация", command=self.open_docs)
        help_menu.add_command(label="О программе", command=self.show_about)
    
    def _setup_ui(self):
        """Настраивает пользовательский интерфейс"""
        # Основной контейнер с прокруткой
        main_frame = ttk.Frame(self)
        main_frame.pack(fill="both", expand=True, padx=5, pady=5)
        
        # Панель инструментов
        self._create_toolbar(main_frame)
        
        # Конфигурация
        self._create_config_section(main_frame)
        
        # Шаблоны
        self._create_template_section(main_frame)
        
        # Получатели
        self._create_recipients_section(main_frame)
        
        # Лог
        self._create_log_section(main_frame)
        
        # Статусная панель
        self._create_status_bar()
    
    def _create_toolbar(self, parent):
        """Создает панель инструментов"""
        toolbar = ttk.Frame(parent)
        toolbar.pack(fill="x", pady=(0, 10))
        
        self.auth_button = ttk.Button(toolbar, text="🔐 Авторизация", command=self.auth)
        self.auth_button.pack(side="left", padx=2)

        self.csv_button = ttk.Button(toolbar, text="📁 CSV", command=self.choose_csv)
        self.csv_button.pack(side="left", padx=2)

        self.attach_button = ttk.Button(toolbar, text="📎 Вложения", command=self.choose_attachments)
        self.attach_button.pack(side="left", padx=2)

        # Показ выбранных файлов
        self.csv_status_label = ttk.Label(toolbar, text="CSV: —")
        self.csv_status_label.pack(side="left", padx=(15, 2))
        self.attach_status_label = ttk.Label(toolbar, text="Вложения: —")
        self.attach_status_label.pack(side="left", padx=2)

        ttk.Separator(toolbar, orient="vertical").pack(side="left", padx=10, fill="y")

        ttk.Button(toolbar, text="▶ Старт", command=self.start_sending).pack(side="left", padx=2)
        ttk.Button(toolbar, text="⏹ Стоп", command=self.stop_sending).pack(side="left", padx=2)
        ttk.Button(toolbar, text="🔧 Тест", command=self.test_send_one).pack(side="left", padx=2)

        # Статус авторизации
        self.auth_status_label = ttk.Label(toolbar, text="Не авторизован", foreground="red")
        self.auth_status_label.pack(side="right", padx=10)

    def _create_config_section(self, parent):
        """Создает секцию конфигурации"""
        config_frame = ttk.LabelFrame(parent, text="Конфигурация")
        config_frame.pack(fill="x", pady=(0, 10))
        
        # Сетка для настроек
        settings_grid = ttk.Frame(config_frame)
        settings_grid.pack(fill="x", padx=10, pady=10)
        
        # Поле для email
        ttk.Label(settings_grid, text="Поле email:").grid(row=0, column=0, sticky="w", padx=5, pady=2)
        self.email_field_combo = ttk.Combobox(settings_grid, textvariable=self.email_field_var, width=20)
        self.email_field_combo.grid(row=0, column=1, sticky="w", padx=5, pady=2)
        
        # Задержка
        ttk.Label(settings_grid, text="Задержка (сек):").grid(row=0, column=2, sticky="w", padx=5, pady=2)
        ttk.Spinbox(settings_grid, from_=1, to=60, textvariable=self.delay_var, width=8).grid(
            row=0, column=3, sticky="w", padx=5, pady=2)
        
        # Максимум за запуск
        ttk.Label(settings_grid, text="Макс. за запуск:").grid(row=0, column=4, sticky="w", padx=5, pady=2)
        ttk.Spinbox(settings_grid, from_=1, to=500, textvariable=self.max_per_run_var, width=8).grid(
            row=0, column=5, sticky="w", padx=5, pady=2)
        
        # CC/BCC
        ttk.Label(settings_grid, text="CC:").grid(row=1, column=0, sticky="w", padx=5, pady=2)
        ttk.Entry(settings_grid, textvariable=self.cc_var, width=30).grid(
            row=1, column=1, sticky="w", padx=5, pady=2)
        
        ttk.Label(settings_grid, text="BCC:").grid(row=1, column=2, sticky="w", padx=5, pady=2)
        ttk.Entry(settings_grid, textvariable=self.bcc_var, width=30).grid(
            row=1, column=3, columnspan=3, sticky="w", padx=5, pady=2)
        
        # Чекбоксы
        ttk.Checkbutton(settings_grid, text="Валидация email", variable=self.validate_emails_var).grid(
            row=2, column=0, sticky="w", padx=5, pady=2)
        ttk.Checkbutton(settings_grid, text="Автосохранение логов", variable=self.auto_save_var).grid(
            row=2, column=1, sticky="w", padx=5, pady=2)
    
    def _create_template_section(self, parent):
        """Создает секцию шаблонов"""
        template_frame = ttk.LabelFrame(parent, text="Шаблон письма")
        template_frame.pack(fill="x", pady=(0, 10))
        
        # Тема
        ttk.Label(template_frame, text="Тема:").grid(row=0, column=0, sticky="w", padx=10, pady=(10, 2))
        subject_entry = ttk.Entry(template_frame, textvariable=self.subject_var, width=80)
        subject_entry.grid(row=0, column=1, sticky="w", padx=5, pady=(10, 2))
        
        # Имя отправителя
        ttk.Label(template_frame, text="Имя отправителя:").grid(row=1, column=0, sticky="w", padx=10, pady=2)
        ttk.Entry(template_frame, textvariable=self.from_name_var, width=30).grid(
            row=1, column=1, sticky="w", padx=5, pady=2)

        # Reply-To (куда отвечать)
        ttk.Label(template_frame, text="Reply-To (ответы сюда):").grid(row=2, column=0, sticky="w", padx=10, pady=2)
        ttk.Entry(template_frame, textvariable=self.reply_to_var, width=30).grid(row=2, column=1, sticky="w", padx=5, pady=2)
        
        # Тело письма
        ttk.Label(template_frame, text="Текст письма:").grid(row=3, column=0, sticky="nw", padx=10, pady=10)
        
        text_frame = ttk.Frame(template_frame)
        text_frame.grid(row=3, column=1, sticky="nsew", padx=5, pady=5)
        
        # Добавляем прокрутку для текстового поля
        text_scrollbar = ttk.Scrollbar(text_frame)
        text_scrollbar.pack(side="right", fill="y")
        
        self.body_text = Text(text_frame, height=8, width=80, wrap="word", 
                             yscrollcommand=text_scrollbar.set)
        self.body_text.pack(side="left", fill="both", expand=True)
        text_scrollbar.config(command=self.body_text.yview)
        
        self.body_text.insert("1.0", self.email_config.body_template)
        
        # Кнопки для тела письма
        button_frame = ttk.Frame(template_frame)
        button_frame.grid(row=4, column=1, sticky="w", padx=5, pady=(0, 10))
        
        ttk.Button(button_frame, text="Загрузить шаблон", command=self.load_template).pack(side="left", padx=2)
        ttk.Button(button_frame, text="Сохранить шаблон", command=self.save_template).pack(side="left", padx=2)
        ttk.Button(button_frame, text="Предпросмотр", command=self.preview_template).pack(side="left", padx=2)
    
    def _create_recipients_section(self, parent):
        """Создает секцию получателей"""
        recipients_frame = ttk.LabelFrame(parent, text="Получатели")
        recipients_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        # Панель инструментов для таблицы
        table_toolbar = ttk.Frame(recipients_frame)
        table_toolbar.pack(fill="x", padx=10, pady=(10, 5))
        
        ttk.Label(table_toolbar, text="Фильтр:").pack(side="left")
        self.filter_var = StringVar()
        ttk.Entry(table_toolbar, textvariable=self.filter_var, width=30).pack(side="left", padx=5)
        ttk.Button(table_toolbar, text="Применить", command=self.apply_filter).pack(side="left", padx=5)
        ttk.Button(table_toolbar, text="Сбросить", command=self.reset_filter).pack(side="left")
        
        ttk.Label(table_toolbar, text="Отображено:").pack(side="left", padx=(20, 5))
        self.display_count_label = ttk.Label(table_toolbar, text="0")
        self.display_count_label.pack(side="left")
        
        # Таблица с прокруткой
        table_container = ttk.Frame(recipients_frame)
        table_container.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        
        # Горизонтальная прокрутка
        h_scrollbar = ttk.Scrollbar(table_container, orient="horizontal")
        h_scrollbar.pack(side="bottom", fill="x")
        
        # Вертикальная прокрутка
        v_scrollbar = ttk.Scrollbar(table_container)
        v_scrollbar.pack(side="right", fill="y")
        
        # Таблица
        columns = ("email", "company", "role", "city", "status")
        self.tree = ttk.Treeview(table_container, columns=columns, show="headings",
                                xscrollcommand=h_scrollbar.set,
                                yscrollcommand=v_scrollbar.set)
        
        # Настройка колонок
        column_widths = {"email": 250, "company": 200, "role": 150, "city": 100, "status": 100}
        for col in columns:
            self.tree.heading(col, text=col.capitalize())
            self.tree.column(col, width=column_widths.get(col, 100))
        
        self.tree.pack(side="left", fill="both", expand=True)
        
        # Конфигурация прокруток
        h_scrollbar.config(command=self.tree.xview)
        v_scrollbar.config(command=self.tree.yview)
        
        # Привязка событий
        self.tree.bind("<ButtonRelease-1>", self.on_tree_select)
        
        # Статистика
        stats_frame = ttk.Frame(recipients_frame)
        stats_frame.pack(fill="x", padx=10, pady=(0, 10))
        
        self.stats_label = ttk.Label(stats_frame, text="Всего: 0 | Отправлено: 0 | Ошибки: 0")
        self.stats_label.pack(side="left")
    
    def _create_log_section(self, parent):
        """Создает секцию лога"""
        log_frame = ttk.LabelFrame(parent, text="Лог выполнения")
        log_frame.pack(fill="both", expand=True)
        
        # Панель инструментов лога
        log_toolbar = ttk.Frame(log_frame)
        log_toolbar.pack(fill="x", padx=10, pady=(10, 5))
        
        ttk.Button(log_toolbar, text="Очистить лог", command=self.clear_log).pack(side="left", padx=2)
        ttk.Button(log_toolbar, text="Сохранить лог", command=self.save_log).pack(side="left", padx=2)
        ttk.Button(log_toolbar, text="Открыть папку логов", command=self.open_logs_folder).pack(side="left", padx=2)
        
        # Текстовое поле лога с прокруткой
        log_container = ttk.Frame(log_frame)
        log_container.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        
        log_scrollbar = ttk.Scrollbar(log_container)
        log_scrollbar.pack(side="right", fill="y")
        
        self.log_text = Text(log_container, height=10, wrap="word", 
                           yscrollcommand=log_scrollbar.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        log_scrollbar.config(command=self.log_text.yview)
        
        # Добавляем теги для цветного вывода
        self.log_text.tag_config("success", foreground="green")
        self.log_text.tag_config("error", foreground="red")
        self.log_text.tag_config("warning", foreground="orange")
        self.log_text.tag_config("info", foreground="blue")
    
    def _create_status_bar(self):
        """Создает статусную панель"""
        self.status_bar = ttk.Frame(self)
        self.status_bar.pack(side="bottom", fill="x", padx=5, pady=5)
        
        self.progress = ttk.Progressbar(self.status_bar, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        self.status_label = ttk.Label(self.status_bar, text="Готов")
        self.status_label.pack(side="right")
    
    def log(self, message: str, level: str = "info"):
        """Записывает сообщение в лог с указанным уровнем"""
        if not hasattr(self, 'log_text') or self.log_text is None:
            return  # Лог еще не создан
            
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted = f"[{timestamp}] {message}\n"
        
        self.log_text.insert("end", formatted, level)
        self.log_text.see("end")
        
        # Автосохранение лога
        if hasattr(self, 'auto_save_var') and self.auto_save_var.get():
            self.save_log_auto()
    
    def clear_log(self):
        """Очищает лог"""
        if hasattr(self, 'log_text'):
            self.log_text.delete("1.0", "end")
    
    def save_log(self):
        """Сохраняет лог в файл"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
            initialfile=f"log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        )
        
        if filename:
            try:
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(self.log_text.get("1.0", "end"))
                self.log(f"Лог сохранен: {filename}", "success")
            except Exception as e:
                self.log(f"Ошибка сохранения лога: {str(e)}", "error")
    
    def save_log_auto(self):
        """Автосохранение лога"""
        log_dir = "logs"
        os.makedirs(log_dir, exist_ok=True)
        
        filename = os.path.join(log_dir, f"log_{datetime.now().strftime('%Y%m%d')}.txt")
        
        try:
            with open(filename, 'a', encoding='utf-8') as f:
                # Получаем только новые записи (последние 100 строк)
                content = self.log_text.get("end-1000c", "end")
                if content.strip():
                    f.write(content)
        except Exception:
            pass
    
    def open_logs_folder(self):
        """Открывает папку с логами"""
        log_dir = "logs"
        if not os.path.exists(log_dir):
            os.makedirs(log_dir, exist_ok=True)
        
        try:
            webbrowser.open(f"file://{os.path.abspath(log_dir)}")
        except Exception:
            messagebox.showwarning("Ошибка", "Не удалось открыть папку логов")
    
    def load_config(self):
        """Загружает конфигурацию из файла"""
        try:
            if os.path.exists(CONFIG_FILE):
                with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    
                    # Обновляем конфигурацию
                    for key, value in data.items():
                        if hasattr(self.email_config, key):
                            setattr(self.email_config, key, value)
                    
                    # Обновляем переменные UI
                    self.from_name_var.set(self.email_config.from_name)
                    self.reply_to_var.set(self.email_config.reply_to)
                    self.subject_var.set(self.email_config.subject_template)
                    self.email_field_var.set(self.email_config.email_field)
                    self.delay_var.set(str(self.email_config.delay_seconds))
                    self.max_per_run_var.set(str(self.email_config.max_per_run))
                    self.cc_var.set(self.email_config.cc_emails)
                    self.bcc_var.set(self.email_config.bcc_emails)
                    self.validate_emails_var.set(self.email_config.validate_emails)
                    self.auto_save_var.set(self.email_config.auto_save_logs)
                    
                    # Загружаем body template (если UI уже создан)
                    if hasattr(self, 'body_text'):
                        self.body_text.delete("1.0", "end")
                        self.body_text.insert("1.0", self.email_config.body_template)
                    
                    # Обновляем StateManager с новым файлом состояния
                    self.state_manager = StateManager(self.email_config.state_file)
                    
                    if hasattr(self, 'log_text'):
                        self.log("Конфигурация загружена", "info")
                        
        except Exception as e:
            if hasattr(self, 'log_text'):
                self.log(f"Ошибка загрузки конфигурации: {str(e)}", "error")
    
    def save_config(self):
        """Сохраняет конфигурацию в файл"""
        try:
            # Обновляем конфигурацию из UI
            self.email_config.from_name = self.from_name_var.get()
            self.email_config.reply_to = self.reply_to_var.get().strip()
            self.email_config.subject_template = self.subject_var.get()
            
            if hasattr(self, 'body_text'):
                self.email_config.body_template = self.body_text.get("1.0", "end-1c")
            
            self.email_config.email_field = self.email_field_combo.get() if hasattr(self, 'email_field_combo') and self.email_field_combo.get() else "email"
            self.email_config.delay_seconds = float(self.delay_var.get())
            self.email_config.max_per_run = int(self.max_per_run_var.get())
            self.email_config.cc_emails = self.cc_var.get()
            self.email_config.bcc_emails = self.bcc_var.get()
            self.email_config.validate_emails = self.validate_emails_var.get()
            self.email_config.auto_save_logs = self.auto_save_var.get()
            
            with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(asdict(self.email_config), f, ensure_ascii=False, indent=2)
            
            self.log("Конфигурация сохранена", "success")
            return True
            
        except Exception as e:
            self.log(f"Ошибка сохранения конфигурации: {str(e)}", "error")
            return False
    
    def load_config_dialog(self):
        """Загружает конфигурацию через диалог"""
        filename = filedialog.askopenfilename(
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
            defaultextension=".json"
        )
        
        if filename:
            try:
                with open(filename, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    
                    # Обновляем конфигурацию
                    for key, value in data.items():
                        if hasattr(self.email_config, key):
                            setattr(self.email_config, key, value)
                
                # Обновляем UI
                self.load_config()
                self.log(f"Конфигурация загружена из {filename}", "success")
            except Exception as e:
                self.log(f"Ошибка загрузки конфигурации: {str(e)}", "error")
    
    def save_config_dialog(self):
        """Сохраняет конфигурацию через диалог"""
        if self.save_config():
            filename = filedialog.asksaveasfilename(
                defaultextension=".json",
                filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
                initialfile="config.json"
            )
            
            if filename:
                try:
                    import shutil
                    shutil.copy2(CONFIG_FILE, filename)
                    self.log(f"Конфигурация сохранена в {filename}", "success")
                except Exception as e:
                    self.log(f"Ошибка сохранения конфигурации: {str(e)}", "error")
    
    def reset_auth(self):
        """Сбрасывает авторизацию (удаляет token.json)"""
        try:
            if os.path.exists(TOKEN_FILE):
                os.remove(TOKEN_FILE)

            self.gmail_service.service = None
            self.gmail_service.email = ""

            try:
                self.auth_status_label.config(text="Не авторизован", foreground="red")
            except Exception:
                pass

            # Вернуть кнопку авторизации (если прятали)
            try:
                if hasattr(self, "auth_button") and hasattr(self, "csv_button"):
                    self.auth_button.config(state="normal")
                    if not self.auth_button.winfo_ismapped():
                        self.auth_button.pack(side="left", padx=2, before=self.csv_button)
            except Exception:
                pass

            self.log("Авторизация сброшена. Нажми 'Авторизация' ещё раз.", "info")
        except Exception as e:
            self.log(f"Не удалось сбросить авторизацию: {e}", "error")

    def auth(self):
        """Выполняет аутентификацию"""
        try:
            success, message = self.gmail_service.authenticate()
            
            if success:
                self.auth_status_label.config(text=f"✅ {self.gmail_service.email}", foreground="green")
                self.log(message, "success")
                
                # Прячем кнопку "Авторизация" после успешного входа
                try:
                    if hasattr(self, "auth_button"):
                        self.auth_button.config(state="disabled")
                        self.auth_button.pack_forget()
                except Exception:
                    pass
                    
            else:
                self.auth_status_label.config(text="❌ Ошибка", foreground="red")
                self.log(message, "error")
                
        except Exception as e:
            self.log(f"Ошибка аутентификации: {str(e)}", "error")
            messagebox.showerror("Ошибка", f"Ошибка аутентификации:\n{str(e)}")
    
    def choose_csv(self):
        """Выбирает CSV файл"""
        filename = filedialog.askopenfilename(
            title="Выберите CSV файл",
            filetypes=[("CSV files", "*.csv"), ("Excel files", "*.xlsx;*.xls"), ("All files", "*.*")]
        )
        
        if filename:
            success, message, count = self.csv_manager.load(filename)
            
            if success:
                self.log(message, "success")
                try:
                    if hasattr(self, "csv_status_label"):
                        self.csv_status_label.config(text=f"CSV: {os.path.basename(self.csv_manager.file_path)}")
                except Exception:
                    pass
                
                # Обновляем combo box с полями
                self.email_field_combo['values'] = self.csv_manager.fieldnames
                
                # Автовыбор поля email
                candidates = self.csv_manager.get_email_field_candidates()
                if candidates:
                    self.email_field_combo.set(candidates[0])
                
                # Обновляем таблицу
                self.refresh_recipients_table()
            else:
                self.log(message, "error")
                messagebox.showerror("Ошибка", message)
    
    def choose_attachments(self):
        """Выбирает вложения"""
        filenames = filedialog.askopenfilenames(
            title="Выберите файлы для вложения",
            filetypes=[
                ("PDF files", "*.pdf"),
                ("Documents", "*.doc;*.docx;*.txt"),
                ("Images", "*.jpg;*.jpeg;*.png"),
                ("All files", "*.*")
            ]
        )
        
        if filenames:
            self.attachment_manager.clear()
            added_count = 0
            
            for filename in filenames:
                if self.attachment_manager.add_attachment(filename):
                    added_count += 1
                else:
                    self.log(f"Файл не добавлен (превышен лимит размера): {os.path.basename(filename)}", "warning")
            
            if added_count > 0:
                attachment_names = [os.path.basename(f) for f in self.attachment_manager.attachments]
                size_mb = self.attachment_manager.get_size_mb()
                
                self.log(f"Добавлено вложений: {added_count}, общий размер: {size_mb:.2f} MB", "success")

                try:
                    if hasattr(self, "attach_status_label"):
                        names = attachment_names
                        if len(names) <= 2:
                            shown = ", ".join(names)
                        else:
                            shown = f"{names[0]}, {names[1]} +{len(names)-2}"
                        self.attach_status_label.config(text=f"Вложения: {shown} ({size_mb:.1f}MB)")
                except Exception:
                    pass
                self.log(f"Файлы: {', '.join(attachment_names)}", "info")
            else:
                self.log("Не удалось добавить вложения", "warning")
    
    def validate_attachments(self):
        """Проверяет вложения"""
        valid, message = self.attachment_manager.validate_attachments()
        
        if valid:
            if self.attachment_manager.attachments:
                size_mb = self.attachment_manager.get_size_mb()
                self.log(f"✅ Вложения проверены: {message}, размер: {size_mb:.2f} MB", "success")
            else:
                self.log("✅ Нет вложений для проверки", "info")
        else:
            self.log(f"❌ Ошибка вложений: {message}", "error")
    
    def load_template(self):
        """Загружает шаблон из файла"""
        filename = filedialog.askopenfilename(
            title="Выберите файл шаблона",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
        )
        
        if filename:
            try:
                with open(filename, 'r', encoding='utf-8') as f:
                    content = f.read()
                
                self.body_text.delete("1.0", "end")
                self.body_text.insert("1.0", content)
                self.log(f"Шаблон загружен: {os.path.basename(filename)}", "success")
            except Exception as e:
                self.log(f"Ошибка загрузки шаблона: {str(e)}", "error")
    
    def save_template(self):
        """Сохраняет шаблон в файл"""
        filename = filedialog.asksaveasfilename(
            title="Сохранить шаблон",
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
            initialfile="template.txt"
        )
        
        if filename:
            try:
                content = self.body_text.get("1.0", "end-1c")
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(content)
                
                self.log(f"Шаблон сохранен: {os.path.basename(filename)}", "success")
            except Exception as e:
                self.log(f"Ошибка сохранения шаблона: {str(e)}", "error")
    
    def preview_template(self):
        """Показывает предпросмотр шаблона"""
        if not self.csv_manager.data:
            messagebox.showwarning("Предупреждение", "Сначала загрузите CSV файл")
            return
        
        # Берем первую запись для предпросмотра
        sample_data = self.csv_manager.data[0] if self.csv_manager.data else {}
        
        subject = self.template_renderer.render(self.subject_var.get(), sample_data)
        body = self.template_renderer.render(self.body_text.get("1.0", "end-1c"), sample_data)
        
        preview_window = Toplevel(self)
        preview_window.title("Предпросмотр шаблона")
        preview_window.geometry("800x600")
        
        # Тема
        ttk.Label(preview_window, text="Тема:", font=("Arial", 10, "bold")).pack(anchor="w", padx=10, pady=(10, 5))
        subject_text = Text(preview_window, height=2, wrap="word")
        subject_text.pack(fill="x", padx=10, pady=(0, 10))
        subject_text.insert("1.0", subject)
        subject_text.config(state="disabled")
        
        # Тело
        ttk.Label(preview_window, text="Тело письма:", font=("Arial", 10, "bold")).pack(anchor="w", padx=10, pady=(10, 5))
        body_text = Text(preview_window, wrap="word")
        body_text.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        body_text.insert("1.0", body)
        body_text.config(state="disabled")
        
        # Toplevel использует общий mainloop приложения
    
    def refresh_recipients_table(self, filter_text: str = ""):
        """Обновляет таблицу получателей (с опциональным фильтром)"""
        # Очищаем таблицу
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        if not self.csv_manager.data:
            return
        
        # Берем превью
        preview_data = self.csv_manager.get_preview()
        email_field = self.email_field_combo.get() if hasattr(self, 'email_field_combo') and self.email_field_combo.get() else "email"
        
        display_count = 0
        for row in preview_data:
            if filter_text:
                blob = " | ".join(str(v) for v in row.values()).lower()
                if filter_text not in blob:
                    continue

            email = row.get(email_field, "")
            company = row.get("company", "")
            role = row.get("role", "")
            city = row.get("city", "")
            
            # Проверяем, был ли уже отправлен
            status = "✅" if self.state_manager and self.state_manager.is_sent(email) else "⏳"
            
            self.tree.insert("", "end", values=(email, company, role, city, status))
            display_count += 1
        
        # Обновляем счетчик
        self.display_count_label.config(text=str(display_count))
        
        # Обновляем статистику
        self.update_stats()
    
    def update_stats(self):
        """Обновляет статистику"""
        if not self.csv_manager.data:
            self.stats_label.config(text="Всего: 0 | Отправлено: 0 | Ошибки: 0")
            return
        
        email_field = self.email_field_combo.get() if hasattr(self, 'email_field_combo') and self.email_field_combo.get() else "email"
        sent_count = 0
        
        for row in self.csv_manager.data:
            email = row.get(email_field, "")
            if email and self.state_manager and self.state_manager.is_sent(email):
                sent_count += 1
        
        total = len(self.csv_manager.data)
        self.stats_label.config(
            text=f"Всего: {total} | Отправлено: {sent_count} | Осталось: {total - sent_count}"
        )
    
    def apply_filter(self):
        """Применяет фильтр к таблице"""
        filter_text = (self.filter_var.get() or "").strip().lower()
        self.refresh_recipients_table(filter_text=filter_text)

    def reset_filter(self):
        """Сбрасывает фильтр"""
        self.filter_var.set("")
        self.refresh_recipients_table(filter_text="")

    def on_tree_select(self, event):
        """Обрабатывает выбор строки в таблице"""
        selection = self.tree.selection()
        if selection:
            values = self.tree.item(selection[0], "values")
            self.log(f"Выбрана запись: {values[0]} - {values[1]}", "info")
    
    def test_send_one(self):
        """Тестовая отправка одного письма"""
        if not self.validate_prerequisites():
            return
        
        # Берем первую запись
        if not self.csv_manager.data:
            self.log("Нет данных для отправки", "error")
            return
        
        email_field = self.email_field_combo.get() if hasattr(self, 'email_field_combo') and self.email_field_combo.get() else "email"
        test_row = self.csv_manager.data[0]
        to_email = test_row.get(email_field, "")
        
        if not to_email:
            self.log("Не найден email для тестовой отправки", "error")
            return
        
        self.log(f"Тестовая отправка на: {to_email}", "info")
        
        # Создаем и отправляем сообщение
        try:
            subject = self.template_renderer.render(self.subject_var.get(), test_row)
            body = self.template_renderer.render(self.body_text.get("1.0", "end-1c"), test_row)
            
            raw_message = self.gmail_service.build_message(
                from_email=self.gmail_service.email,
                from_name=self.from_name_var.get(),
                to_email=to_email,
                subject=subject,
                body=body,
                attachments=self.attachment_manager.attachments,
                cc=self.cc_var.get(),
                bcc=self.bcc_var.get(),
                reply_to=self.reply_to_var.get().strip()
            )
            
            success, message, message_id = self.gmail_service.send_message(
                raw_message, 
                max_retries=1
            )
            
            if success:
                self.log(f"✅ Тест успешен: {message}", "success")
                messagebox.showinfo("Тест", "Тестовая отправка прошла успешно!")
            else:
                self.log(f"❌ Тест не удался: {message}", "error")
                messagebox.showerror("Тест", f"Тестовая отправка не удалась:\n{message}")
                
        except Exception as e:
            self.log(f"❌ Ошибка тестовой отправки: {str(e)}", "error")
            messagebox.showerror("Ошибка", f"Ошибка тестовой отправки:\n{str(e)}")
    
    def validate_prerequisites(self) -> bool:
        """Проверяет все необходимые условия перед отправкой"""
        # Проверка аутентификации
        if not self.gmail_service.service:
            messagebox.showwarning("Предупреждение", "Сначала выполните авторизацию")
            return False
        
        # Проверка CSV
        if not self.csv_manager.data:
            messagebox.showwarning("Предупреждение", "Сначала загрузите CSV файл")
            return False
        
        # Проверка поля email
        email_field = self.email_field_combo.get() if hasattr(self, 'email_field_combo') else ""
        if not email_field:
            messagebox.showwarning("Предупреждение", "Выберите поле для email")
            return False
        
        return True
    
    def start_sending(self):
        """Начинает отправку писем"""
        if self.is_sending:
            self.log("Отправка уже выполняется", "warning")
            return
        
        if not self.validate_prerequisites():
            return
        
        # Подтверждение
        max_per_run = int(self.max_per_run_var.get())
        if not messagebox.askyesno("Подтверждение", 
                                 f"Начать отправку {max_per_run} писем?\n\n"
                                 f"Задержка: {self.delay_var.get()} сек\n"
                                 f"Вложения: {len(self.attachment_manager.attachments)} файлов"):
            return
        
        # Сохраняем конфигурацию
        self.save_config()
        
        # Сбрасываем флаг остановки
        self.stop_requested = False
        
        # Запускаем поток отправки
        self.is_sending = True
        self.status_label.config(text="Отправка...")
        self.progress["value"] = 0
        
        thread = threading.Thread(target=self._send_worker, daemon=True)
        thread.start()
    
    def stop_sending(self):
        """Останавливает отправку"""
        if self.is_sending:
            self.stop_requested = True
            self.log("Запрошена остановка отправки...", "warning")
            self.status_label.config(text="Остановка...")
        else:
            self.log("Отправка не выполняется", "info")
    
    def _send_worker(self):
        """Фоновый процесс отправки"""
        try:
            # Обновляем конфигурацию
            self.email_config.delay_seconds = float(self.delay_var.get())
            self.email_config.max_per_run = int(self.max_per_run_var.get())
            
            # Получаем данные
            email_field = self.email_field_combo.get() if hasattr(self, 'email_field_combo') and self.email_field_combo.get() else "email"
            rows = self.csv_manager.data
            sent_count = 0
            
            # Фильтруем и ограничиваем
            to_send = []
            for row in rows:
                if self.stop_requested:
                    break
                
                email = row.get(email_field, "")
                if not email:
                    continue
                
                # Валидация email
                if self.validate_emails_var.get() and not self.email_validator.is_valid_email(email):
                    self.queue.put(("log", f"❌ Пропущен невалидный email: {email}", "error"))
                    continue
                
                # Проверка, был ли уже отправлен
                if self.state_manager and self.state_manager.is_sent(email):
                    continue
                
                to_send.append((email, row))
                
                if len(to_send) >= self.email_config.max_per_run:
                    break
            
            # Настраиваем прогресс
            self.queue.put(("progress_setup", len(to_send)))
            
            # Создаем лог файл
            log_filename = f"send_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
            log_path = os.path.join(LOGS_DIR, log_filename)
            os.makedirs(LOGS_DIR, exist_ok=True)
            
            with open(log_path, 'w', newline='', encoding='utf-8') as log_file:
                writer = csv.writer(log_file)
                writer.writerow(["timestamp", "email", "company", "status", "message_id", "error"])
                
                # Отправка
                for i, (email, row) in enumerate(to_send, 1):
                    if self.stop_requested:
                        self.queue.put(("log", "Отправка остановлена пользователем", "warning"))
                        break
                    
                    try:
                        # Рендерим шаблоны
                        subject = self.template_renderer.render(self.subject_var.get(), row)
                        body = self.template_renderer.render(self.body_text.get("1.0", "end-1c"), row)
                        
                        # Создаем сообщение
                        raw_message = self.gmail_service.build_message(
                            from_email=self.gmail_service.email,
                            from_name=self.from_name_var.get(),
                            to_email=email,
                            subject=subject,
                            body=body,
                            attachments=self.attachment_manager.attachments,
                            cc=self.cc_var.get(),
                            bcc=self.bcc_var.get(),
                            reply_to=self.reply_to_var.get().strip()  # Исправлено: добавлен reply_to
                        )
                        
                        # Отправляем
                        success, message, message_id = self.gmail_service.send_message(
                            raw_message,
                            max_retries=self.email_config.retry_attempts
                        )
                        
                        if success:
                            # Отмечаем как отправленное
                            if self.state_manager:
                                self.state_manager.mark_sent(email)
                            
                            writer.writerow([datetime.now().isoformat(), email, 
                                           row.get("company", ""), "SENT", message_id, ""])
                            
                            self.queue.put(("log", f"✅ {email}: {message}", "success"))
                            self.queue.put(("update_status", email, "✅"))
                            
                            sent_count += 1
                        else:
                            writer.writerow([datetime.now().isoformat(), email,
                                           row.get("company", ""), "ERROR", "", message])
                            
                            self.queue.put(("log", f"❌ {email}: {message}", "error"))
                            self.queue.put(("update_status", email, "❌"))
                    
                    except Exception as e:
                        error_msg = str(e)
                        writer.writerow([datetime.now().isoformat(), email,
                                       row.get("company", ""), "ERROR", "", error_msg])
                        
                        self.queue.put(("log", f"❌ {email}: {error_msg}", "error"))
                        self.queue.put(("update_status", email, "❌"))
                    
                    # Обновляем прогресс
                    self.queue.put(("progress", i))
                    
                    # Задержка между отправками (если не последнее письмо)
                    if i < len(to_send) and not self.stop_requested:
                        time.sleep(self.email_config.delay_seconds)
            
            # Завершение
            self.queue.put(("complete", sent_count, len(to_send), log_path))
            
        except Exception as e:
            self.queue.put(("error", f"Критическая ошибка в процессе отправки: {str(e)}"))
        
        finally:
            self.is_sending = False
            self.stop_requested = False
    
    def _pump_queue(self):
        """Обрабатывает сообщения из очереди"""
        try:
            while True:
                item = self.queue.get_nowait()
                command = item[0]
                
                if command == "log":
                    message, level = item[1], item[2]
                    self.log(message, level)
                    
                elif command == "progress_setup":
                    total = item[1]
                    self.progress["maximum"] = total
                    self.progress["value"] = 0
                    
                elif command == "progress":
                    current = item[1]
                    self.progress["value"] = current
                    percentage = (current / self.progress["maximum"]) * 100 if self.progress["maximum"] > 0 else 0
                    self.status_label.config(text=f"Отправка... {current}/{self.progress['maximum']} ({percentage:.1f}%)")
                    
                elif command == "update_status":
                    email, status = item[1], item[2]
                    # Обновляем статус в таблице
                    for child in self.tree.get_children():
                        values = self.tree.item(child, "values")
                        if values and values[0] == email:
                            new_values = list(values)
                            new_values[-1] = status
                            self.tree.item(child, values=tuple(new_values))
                            break
                    
                elif command == "complete":
                    sent, total, log_path = item[1], item[2], item[3]
                    self.progress["value"] = total
                    
                    success_rate = (sent / total * 100) if total > 0 else 0
                    
                    summary = (f"Отправка завершена!\n"
                             f"Отправлено: {sent}/{total} ({success_rate:.1f}%)\n"
                             f"Лог сохранен: {log_path}")
                    
                    self.log(summary, "success")
                    self.status_label.config(text="Готов")
                    
                    # Обновляем статистику
                    self.update_stats()
                    
                    # Показываем итог
                    messagebox.showinfo("Завершено", summary)
                    
                elif command == "error":
                    error_msg = item[1]
                    self.log(error_msg, "error")
                    self.status_label.config(text="Ошибка")
                    
        except queue.Empty:
            pass
        
        self.after(100, self._pump_queue)
    
    def clear_sent_history(self):
        """Очищает историю отправленных писем"""
        if messagebox.askyesno("Подтверждение", 
                             "Очистить историю отправленных писем?\n\n"
                             "Это действие нельзя отменить."):
            if self.state_manager:
                self.state_manager.clear()
                self.log("История отправленных писем очищена", "success")
                self.refresh_recipients_table()
    
    def test_connection(self):
        """Тестирует соединение с Gmail API"""
        if not self.gmail_service.service:
            self.log("Сервис не инициализирован", "error")
            return
        
        try:
            # Простой запрос для проверки соединения
            profile = self.gmail_service.service.users().getProfile(userId="me").execute()
            email = profile.get("emailAddress", "")
            
            self.log(f"✅ Соединение с Gmail API установлено\n"
                    f"Пользователь: {email}", "success")
            
        except HttpError as e:
            if e.resp.status == 403:
                self.log("❌ Ошибка доступа. Проверьте права приложения.", "error")
            else:
                self.log(f"❌ Ошибка соединения: {str(e)}", "error")
        except Exception as e:
            self.log(f"❌ Ошибка соединения: {str(e)}", "error")
    
    def export_log(self):
        """Экспортирует лог в различные форматы"""
        # Реализация экспорта лога
        self.save_log()  # Пока просто сохраняем как обычный лог
    
    def open_docs(self):
        """Открывает документацию"""
        webbrowser.open("https://developers.google.com/gmail/api/guides")


    def show_tutorial(self):
        """Открывает встроенную инструкцию (tutorial)"""
        win = Toplevel(self)
        win.title("Как пользоваться")
        win.geometry("900x700")
        win.minsize(700, 500)

        # Верхняя панель кнопок
        container = ttk.Frame(win)
        container.pack(fill="both", expand=True, padx=10, pady=10)

        topbar = ttk.Frame(container)
        topbar.pack(fill="x", pady=(0, 8))

        def open_folder(path: str):
            try:
                if sys.platform.startswith("win"):
                    os.startfile(path)  # type: ignore[attr-defined]
                elif sys.platform == "darwin":
                    subprocess.run(["open", path], check=False)
                else:
                    subprocess.run(["xdg-open", path], check=False)
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось открыть папку:\n{path}\n\n{e}")

        def copy_text():
            try:
                self.clipboard_clear()
                self.clipboard_append(TUTORIAL_TEXT)
                messagebox.showinfo("Готово", "Текст инструкции скопирован в буфер обмена.")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось скопировать текст:\n{e}")

        ttk.Button(topbar, text="Открыть папку данных", command=lambda: open_folder(APP_BASE_DIR)).pack(side="left")
        ttk.Button(topbar, text="Открыть logs", command=lambda: open_folder(data_path("logs"))).pack(side="left", padx=6)
        ttk.Button(topbar, text="Скопировать текст", command=copy_text).pack(side="right")

        # Поле текста со скроллом
        text_frame = ttk.Frame(container)
        text_frame.pack(fill="both", expand=True)

        txt = Text(text_frame, wrap="word", padx=10, pady=10)
        sb = ttk.Scrollbar(text_frame, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)

        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)

        txt.insert("1.0", TUTORIAL_TEXT)
        txt.configure(state="disabled")

    
    def show_about(self):
        """Показывает информацию о программе"""
        about_text = (
            "Gmail Mass Sender Pro\n"
            "Версия 2.0\n\n"
            "Массовая отправка писем через Gmail API\n"
            "Поддержка шаблонов, вложений и истории отправок\n\n"
            "Разработчик: Your Name\n"
            "Лицензия: MIT"
        )
        
        messagebox.showinfo("О программе", about_text)
    
    def on_closing(self):
        """Обработчик закрытия окна"""
        if self.is_sending:
            if not messagebox.askyesno("Подтверждение", 
                                     "Идет отправка писем. Вы уверены, что хотите закрыть программу?"):
                return
        
        # Сохраняем конфигурацию
        self.save_config()
        self.destroy()


def main():
    """Точка входа в программу"""
    # Создаем и запускаем приложение
    app = App()
    
    # Обработчик закрытия окна
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    
    app.mainloop()


if __name__ == "__main__":
    main()