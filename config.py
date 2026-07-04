
# config.py
import os

# Константы для путей
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
IMAGES_DIR = os.path.join(DATA_DIR, "images")
EXCEL_FILE = os.path.join(DATA_DIR, "results.xlsx")
ASSETS = os.path.join(DATA_DIR, "assets")
SESSIONS = os.path.join(DATA_DIR, "sessions")
VOSK_MODEL_PATH = os.path.join(DATA_DIR,"vosk-model-small-ru-0.22")

# Основные изображения
BACKGROUND_IMAGE = os.path.join(ASSETS, "background.jpg")
MASK_IMAGE = os.path.join(ASSETS, "mask.png")



# Создаем директории если их нет
os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(IMAGES_DIR, exist_ok=True)
os.makedirs(SESSIONS, exist_ok=True)

