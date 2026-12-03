from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent

# Acceso a Siesa
SIESA_SHORTCUT_PATH = Path(r"C:\Users\facturacion\Desktop\SIESA.85.lnk")
SIESA_WORKING_DIR = Path(r"U:\uno85c")
SIESA_PEDIDOS_PATH = Path(r"U:\uno85c\eurobelleza\trm")
SIESA_P99_PATH = Path(r"U:\uno85c\eurobelleza\prt")
SIESA_P97_PATH = Path(r"U:\uno85c\eurobelleza\prt")
SIESA_WINDOW_TITLE = "UNO8L"
SCREENSHOTS_DIR = BASE_DIR / "screenshots"
LOGIN_SCREENSHOT_PATTERN = "Login.png"
IMPORT_SCREENSHOT_PATTERN = "Import*.png"

SIESA_USER = "PAGINA"
SIESA_PASSWORD = "PAGINA"

# Secuencias de teclado. Ajustar si el menú cambia.
LOGIN_WAIT_SECONDS = 8
MENU_STEP_WAIT_SECONDS = 2
FILE_PROCESS_WAIT_SECONDS = 12
P99_FILE_ACCESS_ATTEMPTS = 12
P99_FILE_ACCESS_WAIT_SECONDS = 1
SIESA_OPEN_TIMEOUT_SECONDS = 60
SCREEN_CHECK_TIMEOUT_SECONDS = 60
SCREEN_CHECK_INTERVAL_SECONDS = 1
SCREEN_MATCH_CONFIDENCE = 0.55
SCREEN_VISUAL_SIMILARITY_THRESHOLD = 0.72
SIESA_FORCE_MAXIMIZE = False
SIESA_RESET_WINDOW_LAYOUT = True

MENU_SEQUENCE = ["c", "v", "d", "p", "v"]
# Selección del tipo de documento (PV). Solo se necesita una vez por sesión/login en Siesa:
# una vez elegido PV, se mantiene para los siguientes pedidos importados en la misma sesión.
IMPORT_SEQUENCE_DOCUMENT_TYPE = ["f2", "f2", "PV", "enter", "enter"]
IMPORT_SEQUENCE_PREFIX = ["enter", "enter", "enter", "enter", "enter", "enter", "enter", "f2"]
IMPORT_SEQUENCE_SUFFIX = ["enter", "1", "1", "D", "99", "0", "S", "enter", "f10"]

# Generación del reporte P97 de pedidos de venta.
P97_REPORT_ENABLED = True
P97_GENERATE_WITHOUT_ORDERS = True
P97_LOOKBACK_DAYS = 15
P97_REPORT_FILE_NAME = "UCVE1064.P97"
P97_PRE_DOWNLOAD_WAIT_SECONDS = 5
P97_REPORT_WAIT_SECONDS = 15
P97_MENU_SEQUENCE = ["c", "v", "d", "l", "l", "enter", "enter"]
P97_REPORT_SEQUENCE = [
    "{date_from}",
    "{date_to}",
    "0", "0", "0", "0", "0", "0", "0", "0",
    "enter",
    {"wait": P97_PRE_DOWNLOAD_WAIT_SECONDS},
    "D",
    "97",
    "0",
    "S",
    {"wait": P97_REPORT_WAIT_SECONDS},
]

# Carpeta de trabajo local del bot
BOT_WORKDIR = Path(r"C:\Users\facturacion\Desktop\eurobelleza_rpa")
DOWNLOADS_DIR = BOT_WORKDIR / "downloads"
ARCHIVE_DIR = BOT_WORKDIR / "archive"
LOGS_DIR = BOT_WORKDIR / "logs"
STATE_FILE = BOT_WORKDIR / "state.json"
LOCK_FILE = BOT_WORKDIR / "run.lock"

# AWS / S3
AWS_ACCESS_KEY = "REEMPLAZAR_ACCESS_KEY"
AWS_SECRET_KEY = "REEMPLAZAR_SECRET_KEY"
AWS_REGION = "us-east-2"
AWS_BUCKET = "eurobelleza-siesa"
S3_PEDIDOS_PREFIX = "pedidos/"
S3_ERRORES_PREFIX = "errores/"
S3_RESULTADOS_PREFIX = "resultados/"
S3_CONFIRMACIONES_PREFIX = "confirmaciones/"
