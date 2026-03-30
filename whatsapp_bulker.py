"""
WhatsApp Bulker (Rotación de Mensajes).

Requisitos:
- Windows, WhatsApp Web o WhatsApp Desktop ya logueado.
- numbers.xlsx en la misma carpeta que este script.
"""

from __future__ import annotations

import random
import re
import time
import webbrowser
from pathlib import Path
from urllib.parse import quote

import pandas as pd
import pyautogui
import pygetwindow as gw

# -----------------------------------------------------------------------------
# Constantes y Configuración
# -----------------------------------------------------------------------------

# Lista de variantes para rotar y evitar detección de spam
MENSAJES = [
    (
        "Hola! \n"
        "Estoy ayudando a Cafeterias a modernizar su carta con un formato estilo TikTok/Reels. \n"
        "En lugar de un PDF aburrido, los clientes ven videos de las pintas y platos, y el sistema los incentiva a dejar una reseña en Google al instante.\n\n"
        "¿Te paso un ejemplo de cómo se ve?\n"
        "También podés chusmearlo acá  https://lacartaa.com"
    ),
    (
        "Hola! \n"
        "Estoy laburando con cafeterias que quieren mejorar su presencia en Google Maps sin tener que estar pidiendo reseñas todo el tiempo. 📍\n"
        "La idea es una carta QR con videos, bien simple, que guía al cliente a dejar su opinión de forma natural.\n\n"
        "Si querés, te muestro un ejemplo corto.\n"
        "O podés ver de qué va en  https://lacartaa.com"
    ),
    (
        "Hola! \n"
        "Muchas cafeterias ya usan QR en las mesas, pero casi nadie aprovecha esos escaneos. \n"
        "Yo los convierto en una experiencia tipo TikTok, con videos de los productos, y de paso ayuda a sumar reseñas en Google.\n\n"
        "¿Te muestro un caso real?\n"
        "Mientras tanto, acá está la web  https://lacartaa.com"
    )
]

EXCEL_PATH = Path(__file__).resolve().parent / "numbers.xlsx"

# Tiempos de espera (ajustables según la velocidad de tu PC/Internet)
DELAY_AFTER_OPEN = 5       # Espera tras abrir el navegador
DELAY_AFTER_CHAT = 7       # Espera tras abrir el chat para que cargue
DELAY_BETWEEN_MIN = 15     # Mínimo tiempo entre envíos
DELAY_BETWEEN_MAX = 35     # Máximo tiempo entre envíos (aumentado por seguridad)

# Configuración de limpieza de números (Argentina)
JUNK_VALUES = {
    "n/a", "na", "n.a.", "sin número", "sin numero",
    "---", "—", ".", "-", "*", "x", "xxx", "", "nan",
}
AR_MIN_LEN = 12
AR_MAX_LEN = 14
AR_PREFIX = "549"


# -----------------------------------------------------------------------------
# Funciones de Limpieza
# -----------------------------------------------------------------------------

def _digits_only(s: str) -> str:
    return re.sub(r"\D", "", s)

def normalize_argentina(raw: str) -> str | None:
    s = (raw or "").strip()
    if not s:
        return None
    low = s.lower().strip()
    if low in JUNK_VALUES or low == "nan":
        return None

    digits = _digits_only(s)
    if len(digits) < 10:
        return None

    if digits.startswith("0"):
        digits = digits.lstrip("0")

    # Lógica para quitar el '15' de móviles si está presente
    def drop_15_mobile(d: str) -> str:
        if len(d) in (11, 12) and not d.startswith("54"):
            for area_len in (2, 3, 4):
                if area_len + 2 <= len(d) and d[area_len : area_len + 2] == "15":
                    rest = d[:area_len] + d[area_len + 2 :]
                    if len(rest) >= 9:
                        return rest
        if d.startswith("15") and len(d) >= 11:
            return d[2:]
        return d

    digits = drop_15_mobile(digits)
    if len(digits) < 9:
        return None

    if digits.startswith("54"):
        rest = digits[2:]
        if rest.startswith("9"):
            candidate = "54" + rest
        else:
            candidate = "54" + "9" + rest
    elif digits.startswith("9") and len(digits) >= 11:
        candidate = "54" + digits
    else:
        if len(digits) in (9, 10):
            candidate = AR_PREFIX + digits
        else:
            return None

    clean = _digits_only(candidate)
    if not clean.startswith(AR_PREFIX):
        return None
    if not (AR_MIN_LEN <= len(clean) <= AR_MAX_LEN):
        return None
    return clean

def _is_junk(s: str) -> bool:
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return True
    t = str(s).strip().lower()
    if not t or t == "nan":
        return True
    return t in JUNK_VALUES

def read_numbers_from_excel() -> tuple[list[str], list[str]]:
    if not EXCEL_PATH.exists():
        return [], [f"Archivo no encontrado: {EXCEL_PATH}"]

    try:
        df = pd.read_excel(
            EXCEL_PATH,
            sheet_name=0,
            header=None,
            converters={0: str},
            engine="openpyxl",
        )
    except Exception as e:
        return [], [f"Error leyendo Excel: {e}"]

    col = df.iloc[:, 0]
    valid: list[str] = []
    discarded: list[str] = []

    for raw in col:
        s = str(raw).strip() if pd.notna(raw) else ""
        if _is_junk(s):
            if s: discarded.append(s)
            continue
        norm = normalize_argentina(s)
        if norm:
            if norm not in valid:
                valid.append(norm)
        else:
            discarded.append(s)

    return valid, discarded


# -----------------------------------------------------------------------------
# Funciones de Automatización
# -----------------------------------------------------------------------------

def build_wa_url(number: str, message: str) -> str:
    """Construye la URL wa.me con el mensaje específico URL-encoded."""
    encoded = quote(message, safe="")
    return f"https://wa.me/{number}?text={encoded}"

def focus_whatsapp_window() -> bool:
    wins = gw.getWindowsWithTitle("WhatsApp")
    for w in wins:
        if "WhatsApp" in w.title:
            try:
                w.activate()
                return True
            except Exception:
                pass
    return False

def process_number(number: str, message: str) -> bool:
    """
    Abre wa.me con un mensaje específico y realiza la secuencia de envío.
    """
    print(f"   -> Mensaje seleccionado: {message[:30]}...") # Log parcial para control
    
    url = build_wa_url(number, message)
    webbrowser.open(url)
    time.sleep(DELAY_AFTER_OPEN)
    
    # Secuencia para pasar el modal "Abrir WhatsApp"
    pyautogui.press("tab")
    pyautogui.press("tab")
    time.sleep(0.2)
    pyautogui.press("enter")
    
    time.sleep(DELAY_AFTER_CHAT)
    focused = focus_whatsapp_window()
    time.sleep(0.5)
    
    # Asegurar foco
    pyautogui.click()
    
    # Intentar click en botón enviar (coordenadas relativas o absolutas)
    wins = gw.getWindowsWithTitle("WhatsApp")
    if wins:
        win = wins[0]
        button_x = win.left + int(win.width * 0.88)
        button_y = win.top + int(win.height * 0.92)
        pyautogui.click(button_x, button_y)
    else:
        # Fallback pantallas standard
        screen_width, screen_height = pyautogui.size()
        pyautogui.click(int(screen_width * 0.92), int(screen_height * 0.92))
    
    time.sleep(0.3)
    # Fallback Enter
    pyautogui.press("enter")
    
    return focused


# -----------------------------------------------------------------------------
# Main
# -----------------------------------------------------------------------------

def main() -> None:
    print("--- INICIANDO BULKER CON ROTACIÓN DE MENSAJES ---")
    valid, discarded = read_numbers_from_excel()

    if discarded:
        print(f"Descartados: {len(discarded)}")

    if not valid:
        print("No se encontraron números válidos en numbers.xlsx")
        return

    n = len(valid)
    print(f"Números a procesar: {n}")
    print(f"Variantes de mensaje: {len(MENSAJES)}")
    print(f"Delay entre envíos: {DELAY_BETWEEN_MIN}s - {DELAY_BETWEEN_MAX}s")
    print("-" * 40)

    for i, num in enumerate(valid, 1):
        print(f"[{i}/{n}] Procesando: {num}")
        
        # Selección aleatoria del mensaje
        mensaje_elegido = random.choice(MENSAJES)
        
        try:
            process_number(num, mensaje_elegido)
        except Exception as e:
            print(f"   ERROR en envío: {e}")

        if i < n:
            delay = random.uniform(DELAY_BETWEEN_MIN, DELAY_BETWEEN_MAX)
            print(f"   Esperando {delay:.1f}s antes del próximo...")
            time.sleep(delay)

    print("\nProceso finalizado.")

if __name__ == "__main__":
    main()