# -*- coding: utf-8 -*-
"""
╔══════════════════════════════════════════════════════════════════╗
║   Popdata Unicon — Avto-yordamchi                                ║
║   Popdata avtokiritish tizimi                                    ║
║   Windows 8 / 10 / 11 compatible                                ║
╚══════════════════════════════════════════════════════════════════╝
"""

import sys
import os
import csv
import time
import threading
import queue
from dataclasses import dataclass
from enum import Enum

# ─── PyInstaller EXE moslik ───
# .exe sifatida ishga tushganda, ishchi papkani to'g'rilash
# Bu chromedriver.exe, ro'yhat.xlsx va boshqa fayllarni topishni ta'minlaydi
if getattr(sys, 'frozen', False):
    # PyInstaller bilan build qilingan EXE
    _APP_DIR = os.path.dirname(sys.executable)
    os.chdir(_APP_DIR)
else:
    _APP_DIR = os.path.dirname(os.path.abspath(__file__))

import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service

try:
    from pynput import keyboard as _kb
    PYNPUT_BOR = True
except Exception:
    PYNPUT_BOR = False

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

AVTOR = {
    "brend":    "Popdata Unicon",
    "mahsulot": "Mahalla.ijro.uz Avto-yordamchi",
    "versiya":  "v10.0-GUI",
    "muallif":  "Valijon Ergashev",
    "yil":      "2026",
    "tel_raqam":"77 3423321",
    "aloqa":    "Popdata avtokiritish tizimi  •  Namangan Pop tumani Unicon dasturini takomillashtirilgan ver 1.0",
}

# SOZLAMALAR
EXCEL_PATH    = "ro'yhat.xlsx"
NATIJA_LOG    = "natijalar_hisoboti.csv"
NATIJA_XLSX   = "natijalar_hisoboti.xlsx"
PLATFORMA_URL = (
    "https://mahalla.ijro.uz/dashboard/list/population"
    "?region_id=00s0eed0000region000012"
    "&district_id=00s0eed0000region000125"
    "&mahalla_id=66016a6a00016f2f91b2b904"
    "&returnPath=%2Fdashboard%2Fassistance"
)

WAIT_SEC     = 12.0
POLL         = 0.1
ANIQLASH_KUT = 6.0
ANIQLASH_CAP = 30.0

QIDIRISH_QAYTA_MAX     = 6
MANUAL_KUTISH_MAX_SOAT = 6
ESLATMA_ORALIGI_SEC    = 60

TEZLIK_BAZA        = 100
TEZLIK_BOSHLANGICH = 97
TEZLIK_QADAM       = 10
TEZLIK_MIN         = 30
TEZLIK_MAX         = 200

# NATIJA ENUMS
class Natija(Enum):
    KOCHIRIB_BOLMAYDI = "kochirib_bolmaydi"        # rasm 6
    HUDUDDA_TOPILMADI = "hududda_topilmadi"        # rasm 1
    JORIYDA_MAVJUD    = "joriy_mahallada_mavjud"   # rasm 7
    BOSHQA_MFY        = "boshqa_mfy_davom"         # rasm 5
    YANGI_FUQARO      = "forma_tayyor"             # rasm 4
    NOMALUM           = "nomalum_holat"

class Holat(Enum):
    TEKSHIRILMOQDA = "tekshirilmoqda"   # rasm 3
    QAYTA_URIN     = "qayta_urin"       # rasm 2 toast

KUT_HOLATLAR  = {Natija.YANGI_FUQARO, Natija.BOSHQA_MFY}
SKIP_HOLATLAR = {Natija.KOCHIRIB_BOLMAYDI, Natija.HUDUDDA_TOPILMADI,
                 Natija.JORIYDA_MAVJUD, Natija.NOMALUM}

@dataclass
class Fuqaro:
    jshshir: str
    tugilgan_sana: str
    ism_familiya: str = "Noma'lum"
    telefon: str = ""

# OYNALAR — XPATH'LAR
DIALOG_GENERIK = ("//div[@role='dialog'] | //div[contains(@class,'swal2-container')] | "
                  "//div[contains(@class,'modal-content')]")
MAIN_DIALOG = "//div[@role='dialog'][.//*[contains(text(),'Оила аъзолари')]]"
DAVOM_BTN_ANY = "//button[contains(.,'Давом этиш') or contains(.,'Davom etish')]"
BEKOR_BTN_ANY = "//button[contains(.,'Бекор қилиш') or contains(.,'Bekor qilish')]"
FORM_REESTR   = ("//*[contains(text(),'РЕЕСТРДАН') or "
                 "contains(text(),'сиз тўлдирас') or "
                 "contains(text(),'siz to')]")
FORM_TELEFON  = ("//input[contains(@placeholder,'+998')] | "
                 "//*[contains(text(),'телефон рақами')]")
FORM_OILA_SEC = "//*[contains(text(),'Оила маълумотлари')]"
CLOSE_BTN_GENERIK = (
    "//div[@role='dialog']//button[@aria-label='Close'] | "
    "//div[@role='dialog']//button[contains(@class,'close')] | "
    "//div[@role='dialog']//*[contains(@class,'anticon-close')]/.. | "
    "//button[contains(@class,'swal2-cancel')]"
)
SPINNER = ("//*[contains(@class,'loading') or contains(@class,'spinner') or "
           "contains(@class,'skeleton') or contains(@class,'ant-spin')]")
QIDIRISH_BTN = MAIN_DIALOG + "//button[contains(.,'Қидириш') or contains(.,'Qidirish')]"

# TASNIF SIGNALS
SIG_KOCHIRIB  = ["кўчириб бўлмайди", "чириб бўлмайди"]            # rasm 6
SIG_JORIY     = ["қайта қўшиш мумкин эмас", "рўйхатида мавжуд"]   # rasm 7
SIG_HUDUD     = ["ҳудудда топилмаdi", "ҳудудда топилмади", "удудда топилмаdi", "удудда топилмади",
                 "танланган туман"]                              # rasm 1
SIG_BOSHQA    = ["аллақачон рўйхатга олинgan", "эски рўйхат"]     # rasm 3/5
SIG_TEKSHIR   = ["текширил"]                                     # rasm 3
SIG_TOAST_YOQ = ["маълумоти топилмади"]                          # rasm 2
SIG_FORMA     = ["реестрdan", "сиз тўлдирас",
                 "телефон рақами", "оила маълумотlari"]          # rasm 4

def _matnda(txt: str, signs) -> bool:
    return any(s in txt for s in signs)

# JSHSHIR -> BirthDate helper
def jshshir_sana(jshshir: str) -> str:
    try:
        if len(jshshir) != 14 or not jshshir.isdigit():
            return ""
        a = int(jshshir[0])
        k, o, y = jshshir[1:3], jshshir[3:5], jshshir[5:7]
        if a in [1, 2]:   y = "18" + y
        elif a in [3, 4]: y = "19" + y
        elif a in [5, 6]: y = "20" + y
        else: return ""
        return f"{k}.{o}.{y}"
    except Exception:
        return ""

# Loader
def fuqarolarni_yukla(path: str):
    if not os.path.exists(path):
        raise FileNotFoundError(f"Fayl topilmadi: {path}")
    if path.lower().endswith('.csv'):
        df = pd.read_csv(path, dtype=str)
    elif path.lower().endswith('.xlsx'):
        df = pd.read_excel(path, dtype=str, engine='openpyxl')
    else:
        df = pd.read_excel(path, dtype=str)
        
    ism_col = next((c for c in df.columns if any(
        k in str(c).upper() for k in
        ['F.I.O', 'FIO', 'ФИО', 'Ф.И.О', 'ISM', 'Ф.И.Ш'])), None)
        
    tel_col = next((c for c in df.columns if any(
        k in str(c).upper() for k in
        ['TEL', 'TELEFON', 'PHONE', 'ТЕЛ', 'ТЕЛЕФОН', 'CONTACT', 'RAQAM', 'NUMBER'])), None)
        
    result = []
    for _, row in df.iterrows():
        fio = (str(row[ism_col]).strip()
               if ism_col and pd.notna(row.get(ism_col)) else "Noma'lum")
        jshshir = next(
            (str(v).strip().replace('.0', '').replace(' ', '')
             for v in row.values
             if len(str(v).strip().replace('.0', '').replace(' ', '')) == 14
             and str(v).strip().replace('.0', '').replace(' ', '').isdigit()),
            None)
            
        tel = ""
        if tel_col and pd.notna(row.get(tel_col)):
            raw_tel = str(row[tel_col]).strip()
            # Clean non-digits
            cleaned_tel = "".join(filter(str.isdigit, raw_tel))
            if cleaned_tel:
                if len(cleaned_tel) == 9:
                    tel = "+998" + cleaned_tel
                elif len(cleaned_tel) == 12 and cleaned_tel.startswith("998"):
                    tel = "+" + cleaned_tel
                else:
                    tel = cleaned_tel
                    if not tel.startswith("+"):
                        tel = "+" + tel
                        
        if jshshir:
            sana = jshshir_sana(jshshir)
            if sana:
                result.append(Fuqaro(jshshir=jshshir, tugilgan_sana=sana,
                                     ism_familiya=fio, telefon=tel))
        else:
            # check if there's an invalid row with JSHSHIR length mismatch or missing
            # we still add a skeleton Fuqaro with invalid JSHSHIR so validation flags it!
            raw_vals = [str(val).strip() for val in row.values if pd.notna(val)]
            possible_jsh = next((val for val in raw_vals if val.isdigit() and len(val) >= 10), "XATO_JSHSHIR")
            result.append(Fuqaro(jshshir=possible_jsh, tugilgan_sana="", ism_familiya=fio, telefon=tel))
            
    return result

# Active Chrome Overlay Update
def overlay_yangila(driver, app=None):
    try:
        tezlik = app.tezlik_var.get() if app else 97
        pauza = app.pauza_active if app else False
        holat = app.act_status_var.get() if app else "Ishlamoqda"
        
        matn = (
            f"Unicon ⚙ {tezlik}%  |  "
            f"{'⏸ PAUZA (F8)' if pauza else '▶ ISHLAMOQDA'}  |  "
            f"{holat}"
        )
        js = """
        (function(t){
          var id='__sysone_status__';
          var d=document.getElementById(id);
          if(!d){
            d=document.createElement('div');
            d.id=id;
            d.style.cssText='position:fixed;z-index:2147483647;bottom:12px;left:12px;'+
              'background:rgba(10,14,22,.94);color:#7CF6D6;'+
              'font:600 13px/1.4 system-ui,Segoe UI,Arial;padding:8px 13px;'+
              'border:1px solid rgba(124,246,214,.35);'+
              'border-radius:10px;box-shadow:0 6px 22px rgba(0,0,0,.5);'+
              'pointer-events:none;max-width:72vw;letter-spacing:.2px;';
            document.body.appendChild(d);
          }
          d.textContent=t;
        })(arguments[0]);
        """
        driver.execute_script(js, matn)
    except Exception:
        pass

# Chromedriver initialization
def brauzerni_ochish(url, app):
    app.gui_log("Brauzer ochilmoqda...", "system")
    opt = webdriver.ChromeOptions()
    opt.add_argument("--start-maximized")
    opt.add_experimental_option("excludeSwitches", ["enable-automation"])
    opt.add_experimental_option("useAutomationExtension", False)
    
    driver = None
    try:
        driver = webdriver.Chrome(options=opt)
    except Exception as e:
        app.gui_log(f"Standart chromedriver orqali ochib bo'lmadi ({e}). Lokal chromedriver.exe tekshirilmoqda...", "warning")
        local_path = os.path.join(os.getcwd(), "chromedriver.exe")
        if os.path.exists(local_path):
            try:
                service = Service(executable_path=local_path)
                driver = webdriver.Chrome(service=service, options=opt)
            except Exception as e2:
                app.gui_log(f"Lokal drayver orqali ham ochilmadi: {e2}", "error")
                raise e2
        else:
            raise e
            
    driver.get(url)
    return driver

# Calendar Elements
CALENDAR_PANEL = (
    "//div[contains(@class,'ant-picker-dropdown') and not(contains(@class,'ant-picker-dropdown-hidden'))] | "
    "//div[contains(@class,'ant-picker-panel-container')]"
)


# AUTOMATION THREAD
class AutomationEngine(threading.Thread):
    def __init__(self, app, fuqarolar):
        super().__init__()
        self.app = app
        self.fuqarolar = fuqarolar
        self.driver = None
        self.daemon = True

    def run(self):
        try:
            self.execute()
        except Exception as e:
            self.app.gui_log(f"Kutilmagan xatolik: {e}", "error")
        finally:
            self.cleanup()

    def cleanup(self):
        if self.driver:
            try:
                self.driver.quit()
            except Exception:
                pass
        self.app.root.after(0, self.app.on_automation_finished)

    def pauza_kut(self):
        while self.app.pauza_active:
            if self.app.stop_requested:
                break
            time.sleep(0.15)

    def koef(self) -> float:
        try:
            tezlik = self.app.tezlik_var.get()
        except Exception:
            tezlik = 97
        return TEZLIK_BAZA / max(tezlik, 1)

    def nafas(self, sek: float):
        self.pauza_kut()
        if self.app.stop_requested:
            return
        time.sleep(max(sek, 0.0) * self.koef())

    def kut(self, shart_fn, max_sec: float = WAIT_SEC, tavsif: str = "") -> bool:
        sarflandi = 0.0
        while sarflandi < max_sec:
            if self.app.stop_requested:
                return False
            self.pauza_kut()
            try:
                if shart_fn():
                    return True
            except Exception:
                pass
            time.sleep(POLL * self.koef())
            sarflandi += POLL
        if tavsif:
            self.app.gui_log(f"⏳ {tavsif} — vaqt tugadi ({max_sec}s)", "warning")
        return False

    # Selenium helpers
    def bor(self, xpath: str) -> bool:
        try:
            return len(self.driver.find_elements(By.XPATH, xpath)) > 0
        except Exception:
            return False

    def korinadigan_elementlar(self, xpath: str):
        try:
            return [e for e in self.driver.find_elements(By.XPATH, xpath) if e.is_displayed()]
        except Exception:
            return []

    def korinadi(self, xpath: str) -> bool:
        return len(self.korinadigan_elementlar(xpath)) > 0

    def body_matni(self) -> str:
        try:
            return self.driver.find_element(By.TAG_NAME, "body").text
        except Exception:
            return ""

    def elementni_bos(self, el) -> bool:
        try:
            self.driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
            self.driver.execute_script("arguments[0].click();", el)
            return True
        except Exception:
            try:
                el.click()
                return True
            except Exception:
                return False

    def xpath_bos(self, xpath: str, timeout: float = WAIT_SEC) -> bool:
        try:
            btn = WebDriverWait(self.driver, timeout).until(
                EC.element_to_be_clickable((By.XPATH, xpath)))
            return self.elementni_bos(btn)
        except Exception:
            pass
        els = self.korinadigan_elementlar(xpath)
        if els:
            return self.elementni_bos(els[0])
        return False

    def xpath_bos_takror(self, xpath: str, urinish: int = 4,
                         har_urinish_sec: float = 1.0) -> bool:
        for _ in range(urinish):
            if self.app.stop_requested:
                return False
            if self.xpath_bos(xpath, har_urinish_sec):
                return True
            self.nafas(0.15)
        return False

    # Calendar helpers
    def kalendar_bormi(self) -> bool:
        return self.korinadi(CALENDAR_PANEL)

    def kalendarni_yop(self):
        if not self.kalendar_bormi():
            return
        try:
            self.driver.execute_script("document.body.click();")
        except Exception:
            pass
        if self.kalendar_bormi():
            try:
                webdriver.ActionChains(self.driver).send_keys(Keys.ESCAPE).perform()
            except Exception:
                pass
        self.kut(lambda: not self.kalendar_bormi(), max_sec=2)

    # Dialog helpers
    def dialog_bormi(self) -> bool:
        try:
            return any(e.is_displayed() for e in self.driver.find_elements(By.XPATH, DIALOG_GENERIK))
        except Exception:
            return False

    def forma_topildi(self) -> bool:
        return (self.korinadi(FORM_REESTR) or self.korinadi(FORM_TELEFON) or self.korinadi(FORM_OILA_SEC))

    def darhol_oynani_yop(self, max_urinish: int = 6) -> bool:
        self.kalendarni_yop()
        for _ in range(max_urinish):
            if not self.dialog_bormi():
                return True
            if self.kalendar_bormi():
                self.kalendarni_yop(); continue
            if self.korinadi(BEKOR_BTN_ANY):
                if self.xpath_bos(BEKOR_BTN_ANY, 1.5):
                    self.nafas(0.25); continue
            if self.korinadi(CLOSE_BTN_GENERIK):
                if self.xpath_bos(CLOSE_BTN_GENERIK, 1.5):
                    self.nafas(0.25); continue
            try:
                webdriver.ActionChains(self.driver).send_keys(Keys.ESCAPE).perform()
                self.nafas(0.25)
                if not self.dialog_bormi():
                    return True
            except Exception:
                pass
            try:
                self.driver.execute_script("document.body.click();")
                self.nafas(0.2)
            except Exception:
                pass
        return not self.dialog_bormi()

    def mutlaq_yop(self, max_urinish: int = 8) -> bool:
        if self.darhol_oynani_yop(max_urinish=max_urinish):
            return True
        self.app.gui_log("🔄 Oyna yopilmadi — sahifa qayta yuklanmoqda...", "warning")
        try:
            self.driver.get(self.app.url_var.get())
            self.kut(lambda: not self.dialog_bormi(), max_sec=WAIT_SEC,
                     tavsif="Sahifa qayta yuklanishi")
        except Exception as e:
            self.app.gui_log(f"❌ Qayta yuklashda xato: {e}", "error")
        return not self.dialog_bormi()

    def qoshish_oynasini_ochish(self):
        if self.dialog_bormi() or self.kalendar_bormi():
            self.mutlaq_yop()
        qoshish = "//button[contains(.,'Қўшиш') or contains(.,'Qoʻshish')]"
        if not self.xpath_bos_takror(qoshish, urinish=3, har_urinish_sec=WAIT_SEC):
            raise Exception("'Qo'shish' tugmasi topilmadi!")
        if not self.kut(lambda: self.korinadi(MAIN_DIALOG), max_sec=WAIT_SEC,
                        tavsif="Dialog ochilishi"):
            raise Exception("Dialog ochilmadi!")

    def kiritish(self, element, matn: str):
        element.click()
        element.send_keys(Keys.CONTROL + "a")
        element.send_keys(Keys.DELETE)
        element.send_keys(matn)
        self.kut(lambda: element.get_attribute("value") == matn, max_sec=3)

    def malumot_kiritish(self, fuqaro: Fuqaro):
        jshshir_xp = (
            MAIN_DIALOG + "//input[contains(@placeholder,'ЖШШИР') or contains(@placeholder,'JSHSHIR')] | "
            + MAIN_DIALOG + "//*[contains(text(),'ЖШШИР')]/following::input[1]"
        )
        inp = WebDriverWait(self.driver, WAIT_SEC).until(
            EC.element_to_be_clickable((By.XPATH, jshshir_xp)))
        self.kiritish(inp, fuqaro.jshshir)

        sana_xp = (MAIN_DIALOG +
                   "//input[contains(@placeholder,'kk.oo.yyyy') or "
                   "contains(@placeholder,'кк.оо.йййй')]")
        inp = WebDriverWait(self.driver, WAIT_SEC).until(
            EC.element_to_be_clickable((By.XPATH, sana_xp)))
        self.kiritish(inp, fuqaro.tugilgan_sana)

        self.kalendarni_yop()

    def _klassifikatsiya(self):
        if self.kalendar_bormi():
            self.kalendarni_yop()
        txt = self.body_matni().lower()

        # 0) Hali tekshirilmoqda — Davom tugmasi yo'q
        if _matnda(txt, SIG_TEKSHIR) and not self.korinadi(DAVOM_BTN_ANY):
            return Holat.TEKSHIRILMOQDA

        # 1) Ko'chirib bo'lmaydi
        if _matnda(txt, SIG_KOCHIRIB):
            return Natija.KOCHIRIB_BOLMAYDI

        # 2) Joriy MFY'da allaqachon mavjud — Davom YO'Q
        if _matnda(txt, SIG_JORIY) and not self.korinadi(DAVOM_BTN_ANY):
            return Natija.JORIYDA_MAVJUD

        # 3) Ushbu hududda topilmadi
        if _matnda(txt, SIG_HUDUD):
            return Natija.HUDUDDA_TOPILMADI

        # 4) Boshqa MFY — «Давом этиш» tugmasi bor
        if self.korinadi(DAVOM_BTN_ANY):
            return Natija.BOSHQA_MFY
            
        # matn bor, lekin tugma hali chiqmagan -> tekshirilmoqda
        if _matnda(txt, SIG_BOSHQA):
            return Holat.TEKSHIRILMOQDA

        # 5) Forma tayyor — fuqaro topildi, to'ldirishga tayyor
        if self.forma_topildi() or _matnda(txt, SIG_FORMA):
            return Natija.YANGI_FUQARO

        # 6) Toast «Фуқаро маълумоти топилмади» -> qayta qidirish
        if _matnda(txt, SIG_TOAST_YOQ):
            return Holat.QAYTA_URIN

        return None

    def _aniqla_kut(self, max_sec: float = ANIQLASH_KUT):
        boshlanish = time.time()
        deadline = boshlanish + max_sec
        while time.time() < deadline and time.time() < boshlanish + ANIQLASH_CAP:
            if self.app.stop_requested:
                return None
            self.pauza_kut()
            n = self._klassifikatsiya()

            if n is Holat.QAYTA_URIN:
                return Holat.QAYTA_URIN
            if n is Holat.TEKSHIRILMOQDA or self.bor(SPINNER):
                deadline = min(time.time() + max_sec, boshlanish + ANIQLASH_CAP)
            elif isinstance(n, Natija):
                return n

            time.sleep(POLL * self.koef())
        return None

    def _qidirish_bos(self):
        self.kalendarni_yop()
        if not self.xpath_bos(QIDIRISH_BTN, WAIT_SEC):
            raise Exception("Qidirish tugmasi topilmadi!")
        self.nafas(0.3)
        self.kut(lambda: not self.bor(SPINNER), max_sec=WAIT_SEC, tavsif="Server javobi")

    def qidir_va_aniqla(self):
        self._qidirish_bos()
        self.app.gui_log("🔍 Qidirish tugmasi bosildi...", "info")
        self.app.update_active_citizen_status("Qidirilmoqda...")
        natija, urinish = self._aniqla_kut(), 1

        while (natija is None or natija is Holat.QAYTA_URIN) and urinish < QIDIRISH_QAYTA_MAX:
            if self.app.stop_requested:
                break
            urinish += 1
            self.app.gui_log(f"🔁 Ma'lumot chiqmadi — «Қидириш» qayta ({urinish}/{QIDIRISH_QAYTA_MAX})...", "warning")
            self.app.update_active_citizen_status(f"Qayta qidirish {urinish}/{QIDIRISH_QAYTA_MAX}")
            overlay_yangila(self.driver, self.app)
            if self.korinadi(QIDIRISH_BTN):
                self.xpath_bos(QIDIRISH_BTN, WAIT_SEC)
                self.nafas(0.4)
                self.kut(lambda: not self.bor(SPINNER), max_sec=WAIT_SEC,
                         tavsif="Server javobi")
            natija = self._aniqla_kut()

        if natija is None or natija is Holat.QAYTA_URIN:
            natija = Natija.HUDUDDA_TOPILMADI
        return natija, urinish

    # HOLAT 1: TOPILDI / KUTISH (Manual save form)
    def holat_kut_va_davom(self, fuqaro: Fuqaro, natija: Natija, sarlavha: str):
        self.app.gui_log(f"👤 {sarlavha}: {fuqaro.ism_familiya}", "success")
        if natija == Natija.BOSHQA_MFY:
            self.app.gui_log("✋ «Давом этиш» tugmasi bosildi. Formani to'ldirib «Сақлаш» tugmasini bosing.", "info")
        else:
            self.app.gui_log("✋ Formani to'ldirib «Сақлаш» (yoki «Бекор қилиш») tugmasini bosing.", "info")
            
        self.app.gui_log(f"⏳ Oyna yopilguncha kutilmoqda (maks {MANUAL_KUTISH_MAX_SOAT} soat)...", "info")
        self.app.update_active_citizen_status("Qo'lda saqlash kutilmoqda...")
        overlay_yangila(self.driver, self.app)

        boshlanish = time.time()
        deadline = boshlanish + MANUAL_KUTISH_MAX_SOAT * 3600
        keyingi = boshlanish + ESLATMA_ORALIGI_SEC
        yopildi = False
        
        self.app.skip_requested = False # reset flag

        last_sound_time = 0.0
        while time.time() < deadline:
            if self.app.stop_requested:
                break
            if self.app.skip_requested:
                self.app.gui_log("⏭️ Foydalanuvchi interfeys orqali o'tkazib yuborishni tanladi.", "warning")
                self.app.skip_requested = False
                break
                
            # Sound alert check (every 10 seconds)
            if not self.app.mute_sound and (time.time() - last_sound_time >= 10.0):
                try:
                    import winsound
                    winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
                except Exception:
                    pass
                last_sound_time = time.time()
                
            self.pauza_kut()
            if self.kalendar_bormi():
                self.kalendarni_yop()
            if not self.korinadi(MAIN_DIALOG):
                yopildi = True
                break
            if time.time() >= keyingi:
                qoldi = int((deadline - time.time()) / 60)
                self.app.gui_log(f"⏳ ... foydalanuvchi amali kutilmoqda (~{qoldi} daqiqa qoldi)", "info")
                overlay_yangila(self.driver, self.app)
                keyingi = time.time() + ESLATMA_ORALIGI_SEC
            time.sleep(0.15)

        self.mutlaq_yop()
        if yopildi:
            self.log_yoz_local(fuqaro, natija, "Foydalanuvchi qo'lda saqladi/bekor qildi")
            self.app.gui_log("✅ Oyna yopildi — keyingi fuqaroga o'tilmoqda...", "success")
        else:
            self.log_yoz_local(fuqaro, natija, "Xavfsizlik vaqti tugadi yoki o'tkazib yuborildi")
            self.app.gui_log("⏭️ Keyingi fuqaroga o'tkazib yuborildi.", "warning")

    # HOLAT 1.5: AUTO-SAVE
    def holat_avto_saqlash_va_davom(self, fuqaro: Fuqaro, natija: Natija, sarlavha: str) -> bool:
        self.app.gui_log(f"👤 {sarlavha}: {fuqaro.ism_familiya} (Avto-saqlash faol)", "success")
        self.app.update_active_citizen_status("Avtomatik to'ldirilmoqda...")
        overlay_yangila(self.driver, self.app)
        
        # 1. Fill phone number (fallback to GUI default if Excel does not have it)
        phone_val = fuqaro.telefon if fuqaro.telefon else self.app.default_tel_var.get()
        if phone_val:
            phone_xpath = (
                MAIN_DIALOG + "//input[contains(@placeholder,'+998')] | "
                + "//*[contains(text(),'телефон рақами')]/following::input[1] | "
                + "//input[@type='tel']"
            )
            try:
                phone_inputs = self.korinadigan_elementlar(phone_xpath)
                if phone_inputs:
                    self.app.gui_log(f"📞 Telefon raqami kiritilmoqda: {phone_val}", "info")
                    self.kiritish(phone_inputs[0], phone_val)
                    self.nafas(0.3)
            except Exception as e:
                self.app.gui_log(f"⚠️ Telefon kiritishda xato: {e}", "warning")
                
        # 2. Select required dropdown fields (Xonadon, Oila, Oila a'zo turi)
        self.ant_select_option("Хонадон", "Xonadon", 0)
        self.ant_select_option("Оила", "Oila", 0)
        self.ant_select_option("аъзо", "a'zo", 0)
        
        # 3. Kechikish (Delay) - wait as configured before clicking save
        delay = self.app.auto_save_delay_var.get()
        self.app.gui_log(f"⏱️ {delay} soniya kutilmoqda...", "info")
        self.nafas(delay)
        
        # 4. Find and click "Saqlash" button
        save_xpath = (
            MAIN_DIALOG + "//button[contains(.,'Сақлаш') or contains(.,'Saqlash') or contains(.,'Сохранить') or contains(.,'Save')]"
        )
        if self.xpath_bos(save_xpath, WAIT_SEC):
            self.app.gui_log("💾 'Saqlash' tugmasi bosildi. Oyna yopilishi kutilmoqda...", "info")
            yopildi = self.kut(lambda: not self.dialog_bormi(), max_sec=3.5)
            if yopildi:
                self.log_yoz_local(fuqaro, natija, "Avtomatik saqlandi")
                return True
            else:
                self.app.gui_log("⚠️ Oyna yopilmadi. Avto-saqlash to'xtatildi, qo'lda saqlashingiz kutilmoqda...", "warning")
        else:
            self.app.gui_log("⚠️ 'Saqlash' tugmasi topilmadi. Avto-saqlash to'xtatildi, qo'lda saqlashingiz kutilmoqda...", "warning")
            
        # Fallback to manual wait
        self.holat_kut_va_davom(fuqaro, natija, sarlavha)
        return False

    def ant_select_option(self, label_cyr: str, label_lat: str, index: int = 0) -> bool:
        try:
            # Locate the select element using its adjacent labels (Latin or Cyrillic)
            select_xpath = (
                f"//*[contains(text(),'{label_cyr}') or contains(text(),'{label_lat}')]/following::div[contains(@class,'ant-select-selector')][1] | "
                f"//*[contains(text(),'{label_cyr}') or contains(text(),'{label_lat}')]/following::span[contains(@class,'ant-select-selector')][1] | "
                f"//*[contains(text(),'{label_cyr}') or contains(text(),'{label_lat}')]/following::div[contains(@class,'ant-select')][1] | "
                f"//label[contains(.,'{label_cyr}') or contains(.,'{label_lat}')]/following::div[contains(@class,'ant-select-selector')][1]"
            )
            selects = self.korinadigan_elementlar(select_xpath)
            if not selects:
                return False
                
            select_element = selects[0]
            
            # Click select selector specifically to expand option panel
            clickable_el = select_element
            try:
                selector = select_element.find_element(By.XPATH, ".//div[contains(@class,'ant-select-selector')]")
                if selector:
                    clickable_el = selector
            except Exception:
                pass
                
            self.app.gui_log(f"🔘 '{label_lat}/{label_cyr}' dropdown ochilmoqda...", "info")
            self.elementni_bos(clickable_el)
            self.nafas(0.6) # Wait for overlay rendering in DOM
            
            # Locate active options list in active visible overlay to avoid old overlays
            active_overlay_xpath = (
                "//div[contains(@class,'ant-select-dropdown') and not(contains(@class,'hidden')) and not(contains(@class,'ant-select-dropdown-hidden')) and not(contains(@style,'display: none'))]"
            )
            option_xpath = (
                active_overlay_xpath + "//*[contains(@class,'ant-select-item-option-content') or contains(@class,'ant-select-item-option') or contains(@class,'ant-select-tree-treenode')]"
                + " | " + active_overlay_xpath + "//div[@role='option']"
                + " | " + active_overlay_xpath + "//li[contains(@class,'ant-select-dropdown-menu-item')]"
                + " | //div[contains(@class,'ant-select-item-option-content')]"
            )
            
            # Dynamic wait until options are visible (max 2.0s)
            options = []
            sarf = 0.0
            while sarf < 2.0:
                options = self.korinadigan_elementlar(option_xpath)
                if options:
                    break
                # Try focusing input in case dropdown requires typing activation
                if sarf > 0.8:
                    try:
                        input_el = select_element.find_element(By.XPATH, ".//input")
                        self.elementni_bos(input_el)
                    except Exception:
                        pass
                self.nafas(0.15)
                sarf += 0.15
            
            if options:
                valid_options = [o for o in options if o.is_displayed()]
                if not valid_options:
                    valid_options = options
                    
                target = valid_options[min(index, len(valid_options) - 1)]
                val_text = target.text.strip()
                self.app.gui_log(f"👉 '{label_lat}/{label_cyr}' -> '{val_text}' tanlandi", "info")
                self.elementni_bos(target)
                self.nafas(0.6)
                return True
            else:
                self.app.gui_log(f"⚠️ '{label_lat}/{label_cyr}' uchun variantlar topilmadi", "warning")
                self.driver.execute_script("document.body.click();")
                return False
        except Exception as e:
            self.app.gui_log(f"⚠️ '{label_lat}/{label_cyr}' dropdown to'ldirishda xato: {e}", "warning")
            try:
                self.driver.execute_script("document.body.click();")
            except Exception:
                pass
            return False

    # HOLAT 2: SKIP
    def holat_skip(self, fuqaro: Fuqaro, natija: Natija, sabab: str, urinish=None):
        self.app.gui_log(f"⏭  {sabab} → dialog yopilib keyingisiga o'tilmoqda...", "warning")
        self.app.update_active_citizen_status(f"O'tkazilmoqda: {sabab}")
        overlay_yangila(self.driver, self.app)
        if self.korinadi(BEKOR_BTN_ANY):
            self.xpath_bos(BEKOR_BTN_ANY, 2.0)
            self.nafas(0.4)
        ok = self.mutlaq_yop()
        self.log_yoz_local(fuqaro, natija, sabab + ("" if ok else " (sahifa qayta yuklandi)"), urinish)

    # Logger
    def log_yoz_local(self, fuqaro: Fuqaro, natija: Natija, izoh: str = "", urinish=None):
        vaqt = time.strftime("%Y-%m-%d %H:%M:%S")
        qator = {
            "№": len(self.app.results_log) + 1,
            "F.I.O": fuqaro.ism_familiya,
            "JSHSHIR (PNFL)": fuqaro.jshshir,
            "Tug'ilgan sana": fuqaro.tugilgan_sana,
            "Natija": natija.value,
            "Qidirish urinishlari": urinish if urinish else "",
            "Izoh": izoh,
            "Vaqt": vaqt,
        }
        self.app.results_log.append(qator)
        try:
            yangi = not os.path.exists(NATIJA_LOG)
            with open(NATIJA_LOG, "a", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                if yangi:
                    w.writerow(list(qator.keys()))
                w.writerow(list(qator.values()))
        except Exception as e:
            self.app.gui_log(f"⚠️ CSV yozishda xato: {e}", "error")
        try:
            pd.DataFrame(self.app.results_log).to_excel(NATIJA_XLSX, index=False)
        except Exception as e:
            self.app.gui_log(f"⚠️ XLSX yozishda xato: {e}", "error")

    # Main core logic runner
    def execute(self):
        self.app.gui_log("🚀 Avtomatizatsiya jarayoni boshlandi.", "system")
        self.app.gui_log("🔐 XAVFSIZLIK PROTOKOLI: Barcha ma'lumotlar faqat kompyuterning o'zida qayta ishlanadi. Tashqi serverlarga hech qanday ma'lumot uzatilmaydi.", "success")
        url = self.app.url_var.get()
        
        try:
            self.driver = brauzerni_ochish(url, self.app)
        except Exception as e:
            self.app.gui_log(f"❌ Xato: Brauzer ochilmadi: {e}", "error")
            self.app.root.after(0, lambda: self.app.on_automation_finished("Brauzer ochilmadi! ChromeDriver yoki Google Chrome o'rnatilganini tekshiring."))
            return

        overlay_yangila(self.driver, self.app)
        
        # Request login inside Tkinter safely
        self.app.gui_log("🔐 Iltimos, brauzerda tizimga kiring. So'ngra chiqqan bildirishnomada OK bosing.", "warning")
        self.app.update_active_citizen_status("Tizimga kirish kutilmoqda...")
        
        prompt_done = queue.Queue()
        def show_prompt():
            messagebox.showinfo("Tizimga kirish", 
                                "Brauzerda mahalla.ijro.uz tizimiga kiring.\nSahifa to'liq ochilgach, davom etish uchun ushbu bildirishnomada OK bosing.")
            prompt_done.put(True)
            
        self.app.root.after(0, show_prompt)
        prompt_done.get() # blocks thread safely until user clicks OK
        
        if self.app.stop_requested:
            return
            
        self.app.gui_log("🟢 Tizimga kirildi. Qidiruv jarayoni boshlanmoqda...", "success")
        self.app.update_active_citizen_status("Boshlanmoqda...")
        
        ok = err = 0
        total = len(self.fuqarolar)
        
        # Enable sound alert at the start
        last_sound_time = 0.0
        
        for i, fuqaro in enumerate(self.fuqarolar, 1):
            if self.app.stop_requested:
                break
                
            self.pauza_kut()
            if self.app.stop_requested:
                break
                
            # Update Active Citizen panel and table row in GUI
            self.app.root.after(0, lambda f=fuqaro, idx=i: self.app.update_active_citizen(f, idx, total))
            self.app.update_tree_row(i - 1, "🔄 Kiritilmoqda...", "active")
            self.app.gui_log(f"[{i}/{total}] {fuqaro.ism_familiya} ({fuqaro.jshshir}) tekshirilmoqda...", "info")
            overlay_yangila(self.driver, self.app)
            
            urinish = None
            try:
                self.qoshish_oynasini_ochish()
                if self.app.stop_requested: break
                
                self.malumot_kiritish(fuqaro)
                if self.app.stop_requested: break
                
                natija, urinish = self.qidir_va_aniqla()
                if self.app.stop_requested: break
                
                self.app.gui_log(f"📌 Natija: {natija.value} (urinish: {urinish})", "info")
                
                if natija in KUT_HOLATLAR:
                    sarlavha = "Ma'lumot topildi" if natija == Natija.YANGI_FUQARO else "Boshqa MFY (Davom etish)"
                    
                    if self.app.auto_save_var.get():
                        row_lbl = "🔄 Avto-saqlanmoqda..."
                        self.app.update_tree_row(i - 1, row_lbl, "active")
                        
                        avto_ok = self.holat_avto_saqlash_va_davom(fuqaro, natija, sarlavha)
                        if avto_ok:
                            pass
                    else:
                        row_lbl = "🟡 Forma (Saqlash kutilmoqda)" if natija == Natija.YANGI_FUQARO else "🟡 Boshqa MFY (Davom etish)"
                        self.app.update_tree_row(i - 1, row_lbl, "skipped")
                        self.holat_kut_va_davom(fuqaro, natija, sarlavha)
                    
                    if natija == Natija.YANGI_FUQARO:
                        self.app.update_tree_row(i - 1, "✅ Muvaffaqiyatli saqlandi", "success")
                        self.app.root.after(0, lambda: self.app.success_var.set(self.app.success_var.get() + 1))
                    else:
                        self.app.update_tree_row(i - 1, "⏭️ Boshqa MFY o'tkazildi", "skipped")
                        self.app.root.after(0, lambda: self.app.skip_boshqa_var.set(self.app.skip_boshqa_var.get() + 1))
                        self.app.root.after(0, lambda: self.app.skipped_var.set(self.app.skipped_var.get() + 1))
                else:
                    sabab = ""
                    row_tag = "skipped"
                    if natija == Natija.KOCHIRIB_BOLMAYDI:
                        sabab = "Ko'chirib bo'lmaydi"
                        self.app.update_tree_row(i - 1, "⏭️ Ko'chirib bo'lmaydi", "skipped")
                        self.app.root.after(0, lambda: self.app.skip_kochirib_var.set(self.app.skip_kochirib_var.get() + 1))
                    elif natija == Natija.HUDUDDA_TOPILMADI:
                        sabab = f"Hududda topilmadi ({urinish} urinish)"
                        self.app.update_tree_row(i - 1, "⏭️ Hududda topilmadi", "skipped")
                        self.app.root.after(0, lambda: self.app.skip_hudud_var.set(self.app.skip_hudud_var.get() + 1))
                    elif natija == Natija.JORIYDA_MAVJUD:
                        sabab = "Joriy MFY'da mavjud"
                        self.app.update_tree_row(i - 1, "⏭️ Joriyda bor (Mavjud)", "skipped")
                        self.app.root.after(0, lambda: self.app.skip_joriy_var.set(self.app.skip_joriy_var.get() + 1))
                    else:
                        sabab = "Noma'lum holat"
                        self.app.update_tree_row(i - 1, "❌ Noma'lum holat", "error")
                        row_tag = "error"
                        
                    self.app.root.after(0, lambda: self.app.skipped_var.set(self.app.skipped_var.get() + 1))
                    self.holat_skip(fuqaro, natija, sabab, urinish)
                    
                ok += 1
                
            except Exception as e:
                self.app.gui_log(f"❌ Xatolik [{fuqaro.ism_familiya}]: {e}", "error")
                self.app.update_tree_row(i - 1, f"❌ Xatolik: {e}", "error")
                err += 1
                self.app.root.after(0, lambda: self.app.errors_var.set(self.app.errors_var.get() + 1))
                try:
                    self.log_yoz_local(fuqaro, Natija.NOMALUM, f"Dastur xatosi: {e}", urinish)
                    self.mutlaq_yop()
                except Exception:
                    pass
            
            # Increment processed count and update progress
            self.app.root.after(0, lambda idx=i: self.app.processed_var.set(idx))
            self.app.root.after(0, lambda idx=i: self.app.progress_bar.configure(value=(idx / total) * 100))
            
            if self.dialog_bormi() or self.kalendar_bormi():
                self.mutlaq_yop()
                
        # Loop complete
        status_msg = f"Ish yakunlandi. Muvaffaqiyatli: {ok} | Xatolar: {err}"
        self.app.gui_log(f"🏁 {status_msg}", "system")
        self.app.gui_log(f"📄 Natijalar: '{NATIJA_LOG}' va '{NATIJA_XLSX}' fayllariga saqlandi.", "success")
        
        self.app.root.after(0, lambda m=status_msg: self.app.on_automation_finished(m))


# GUI APPLICATION
class SysOneGUI:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{AVTOR['mahsulot']} — {AVTOR['versiya']}")
        self.root.geometry("1100x750")
        self.root.configure(bg="#0f172a")
        self.root.minsize(1050, 680)
        
        # Center Window
        self.root.update_idletasks()
        width = 1100
        height = 750
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
        
        # Styles config
        self.setup_styles()
        
        # Colors dictionary
        self.colors = {
            "slate_900": "#0f172a",
            "slate_800": "#1e293b",
            "slate_700": "#334155",
            "slate_400": "#94a3b8",
            "slate_100": "#f1f5f9",
            "emerald": "#10b981",
            "emerald_hover": "#059669",
            "amber": "#f59e0b",
            "amber_hover": "#d97706",
            "rose": "#f43f5e",
            "rose_hover": "#e11d48",
            "blue": "#3b82f6",
            "blue_hover": "#2563eb",
            "indigo": "#6366f1",
            "indigo_hover": "#4f46e5"
        }
        
        # App state variables
        self.file_path_var = tk.StringVar(value="ro'yhat.xlsx")
        self.url_var = tk.StringVar(value=PLATFORMA_URL)
        self.tezlik_var = tk.IntVar(value=97)
        self.status_var = tk.StringVar(value="Tayyor 🟢")
        self.auto_save_var = tk.BooleanVar(value=True)
        self.auto_save_delay_var = tk.DoubleVar(value=1.5)
        self.default_tel_var = tk.StringVar(value="+998990000000")
        
        # Stats variables
        self.total_var = tk.IntVar(value=0)
        self.processed_var = tk.IntVar(value=0)
        self.success_var = tk.IntVar(value=0)
        self.skipped_var = tk.IntVar(value=0)
        self.errors_var = tk.IntVar(value=0)
        
        # Detailed skips
        self.skip_kochirib_var = tk.IntVar(value=0)
        self.skip_hudud_var = tk.IntVar(value=0)
        self.skip_joriy_var = tk.IntVar(value=0)
        self.skip_boshqa_var = tk.IntVar(value=0)
        
        # Active citizen variables
        self.act_fio_var = tk.StringVar(value="-")
        self.act_jshshir_var = tk.StringVar(value="-")
        self.act_sana_var = tk.StringVar(value="-")
        self.act_status_var = tk.StringVar(value="-")
        
        # Load previous results log from Excel if exists
        self.results_log = []
        if os.path.exists(NATIJA_XLSX):
            try:
                df = pd.read_excel(NATIJA_XLSX, dtype=str)
                self.results_log = df.to_dict('records')
            except Exception:
                self.results_log = []
        
        # Thread states
        self.engine_thread = None
        self.running = False
        self.pauza_active = False
        self.stop_requested = False
        self.skip_requested = False
        self._ctrl_pressed = False
        self.mute_sound = False
        
        # Build UI
        self.create_widgets()
        
        # Load initial excel citizens count if file exists
        self.update_loaded_count()
        
        # Setup hotkeys
        self.setup_hotkeys()
        
        # Handle close window
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        
        # Flat Progressbar style
        style.configure("Horizontal.TProgressbar",
                        thickness=10,
                        troughcolor="#1e293b",
                        background="#10b981",
                        borderwidth=0)
                        
        # Treeview styling
        style.configure("Treeview", 
                        background="#1e293b", 
                        foreground="#f1f5f9", 
                        fieldbackground="#1e293b", 
                        rowheight=22,
                        font=("Segoe UI", 9))
        style.map("Treeview", 
                  background=[("selected", "#334155")],
                  foreground=[("selected", "#f1f5f9")])
        style.configure("Treeview.Heading", 
                        background="#334155", 
                        foreground="#f1f5f9", 
                        font=("Segoe UI", 9, "bold"))

    def create_card(self, parent, title):
        card = tk.Frame(parent, bg="#1e293b", bd=0, highlightthickness=1, highlightbackground="#334155")
        if title:
            lbl = tk.Label(card, text=title.upper(), bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9, "bold"))
            lbl.pack(anchor="w", padx=12, pady=(10, 5))
        return card

    def bind_hover(self, btn, normal_bg, hover_bg):
        btn.bind("<Enter>", lambda e: btn.configure(bg=hover_bg))
        btn.bind("<Leave>", lambda e: btn.configure(bg=normal_bg))

    def create_widgets(self):
        main_container = tk.Frame(self.root, bg="#0f172a")
        main_container.pack(fill="both", expand=True, padx=15, pady=15)
        
        # Left Panel (Controls, Table and Stats)
        left_frame = tk.Frame(main_container, bg="#0f172a")
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 10))
        
        # Right Panel (Live log terminal)
        right_frame = tk.Frame(main_container, bg="#0f172a")
        right_frame.pack(side="right", fill="both", expand=True, padx=(10, 0))
        
        # ------------------ LEFT COLUMN WIDGETS ------------------
        
        # 1. Header Card
        header_card = tk.Frame(left_frame, bg="#1e293b", bd=0, highlightthickness=1, highlightbackground="#4f46e5")
        header_card.pack(fill="x", pady=(0, 10))
        
        title_lbl = tk.Label(header_card, text=AVTOR["mahsulot"].upper(), bg="#1e293b", fg="#f1f5f9", font=("Segoe UI", 15, "bold"))
        title_lbl.pack(anchor="w", padx=15, pady=(12, 2))
        
        author_lbl = tk.Label(header_card, text=f"Versiya: {AVTOR['versiya']} | Muallif: {AVTOR['muallif']} | Brand: {AVTOR['brend']}", 
                              bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 8))
        author_lbl.pack(anchor="w", padx=15, pady=(0, 12))
        
        # 2. Config Card
        config_card = self.create_card(left_frame, "Sozlamalar (Configuration)")
        config_card.pack(fill="x", pady=5)
        
        cfg_inner = tk.Frame(config_card, bg="#1e293b")
        cfg_inner.pack(fill="x", padx=12, pady=(5, 12))
        
        # File selector path
        tk.Label(cfg_inner, text="Excel ro'yxat fayli:", bg="#1e293b", fg="#f1f5f9", font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", pady=4)
        self.file_entry = tk.Entry(cfg_inner, textvariable=self.file_path_var, bg="#0f172a", fg="#f1f5f9", bd=0, relief="flat", insertbackground="white", font=("Segoe UI", 9))
        self.file_entry.grid(row=0, column=1, sticky="ew", padx=8, pady=4, ipady=3)
        
        self.browse_btn = tk.Button(cfg_inner, text="Tanlash...", bg="#334155", fg="white", activebackground="#475569", activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 9), command=self.browse_file)
        self.browse_btn.grid(row=0, column=2, sticky="e", pady=4, ipadx=10)
        self.bind_hover(self.browse_btn, "#334155", "#475569")
        
        # Platform URL
        tk.Label(cfg_inner, text="Platforma URL manzili:", bg="#1e293b", fg="#f1f5f9", font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", pady=4)
        self.url_entry = tk.Entry(cfg_inner, textvariable=self.url_var, bg="#0f172a", fg="#f1f5f9", bd=0, relief="flat", insertbackground="white", font=("Segoe UI", 9))
        self.url_entry.grid(row=1, column=1, columnspan=2, sticky="ew", padx=8, pady=4, ipady=3)
        
        # Speed slider
        speed_frame = tk.Frame(cfg_inner, bg="#1e293b")
        speed_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        
        self.speed_label = tk.Label(speed_frame, text=f"Tezlik: {self.tezlik_var.get()}%", bg="#1e293b", fg="#f1f5f9", font=("Segoe UI", 9, "bold"))
        self.speed_label.pack(side="left", padx=(0, 10))
        
        self.speed_slider = tk.Scale(speed_frame, from_=TEZLIK_MIN, to=TEZLIK_MAX, variable=self.tezlik_var, orient="horizontal", bg="#1e293b", fg="#f1f5f9", 
                                     troughcolor="#0f172a", activebackground="#10b981", highlightthickness=0, bd=0, showvalue=False, command=self.on_speed_change)
        self.speed_slider.pack(side="left", fill="x", expand=True)
        
        # Auto-Save configuration (Row 3)
        autosave_frame = tk.Frame(cfg_inner, bg="#1e293b")
        autosave_frame.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        
        self.autosave_chk = tk.Checkbutton(autosave_frame, text="Avtomatik saqlash (Auto-Save)", variable=self.auto_save_var,
                                           bg="#1e293b", fg="#f1f5f9", selectcolor="#0f172a", activebackground="#1e293b", activeforeground="#f1f5f9",
                                           font=("Segoe UI", 9, "bold"), bd=0, highlightthickness=0)
        self.autosave_chk.pack(side="left", padx=(0, 10))
        
        self.delay_label = tk.Label(autosave_frame, text="Kechikish (soniya):", bg="#1e293b", fg="#f1f5f9", font=("Segoe UI", 9))
        self.delay_label.pack(side="left", padx=(10, 5))
        
        self.delay_slider = tk.Scale(autosave_frame, from_=0.5, to=5.0, resolution=0.5, variable=self.auto_save_delay_var, orient="horizontal", bg="#1e293b", fg="#f1f5f9",
                                     troughcolor="#0f172a", activebackground="#10b981", highlightthickness=0, bd=0, showvalue=True, length=120)
        self.delay_slider.pack(side="left", padx=(5, 0))
        
        # Default fallback phone row (Row 4)
        defphone_frame = tk.Frame(cfg_inner, bg="#1e293b")
        defphone_frame.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        
        tk.Label(defphone_frame, text="Standart tel (agar Excelda yo'q bo'lsa):", bg="#1e293b", fg="#f1f5f9", font=("Segoe UI", 9)).pack(side="left", padx=(0, 5))
        self.defphone_entry = tk.Entry(defphone_frame, textvariable=self.default_tel_var, bg="#0f172a", fg="#f1f5f9", bd=0, relief="flat", insertbackground="white", font=("Segoe UI", 9), width=15)
        self.defphone_entry.pack(side="left", padx=5, ipady=3)
        
        cfg_inner.columnconfigure(1, weight=1)
        
        # 3. Control Panel Card
        controls_card = self.create_card(left_frame, "Boshqaruv Tugmalari (Controls)")
        controls_card.pack(fill="x", pady=5)
        
        btn_frame = tk.Frame(controls_card, bg="#1e293b")
        btn_frame.pack(fill="x", padx=12, pady=(5, 12))
        
        self.start_btn = tk.Button(btn_frame, text="Boshlash ▶", bg=self.colors["emerald"], fg="#0f172a", activebackground=self.colors["emerald_hover"], activeforeground="#0f172a", relief="flat", bd=0, font=("Segoe UI", 10, "bold"), command=self.start_automation)
        self.start_btn.pack(side="left", fill="x", expand=True, padx=4, ipady=8)
        self.bind_hover(self.start_btn, self.colors["emerald"], self.colors["emerald_hover"])
        
        self.retry_btn = tk.Button(btn_frame, text="Xatolarni qayta ishlash 🔁", bg=self.colors["indigo"], fg="white", activebackground=self.colors["indigo_hover"], activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 10, "bold"), command=self.start_retry_automation)
        self.retry_btn.pack(side="left", fill="x", expand=True, padx=4, ipady=8)
        self.bind_hover(self.retry_btn, self.colors["indigo"], self.colors["indigo_hover"])
        
        self.pause_btn = tk.Button(btn_frame, text="Pauza ⏸", bg=self.colors["slate_700"], fg="white", activebackground=self.colors["slate_700"], activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 10, "bold"), command=self.toggle_pauza, state="disabled")
        self.pause_btn.pack(side="left", fill="x", expand=True, padx=4, ipady=8)
        
        self.skip_btn = tk.Button(btn_frame, text="O'tkazib yuborish ⏭", bg=self.colors["slate_700"], fg="white", activebackground=self.colors["slate_700"], activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 10, "bold"), command=self.skip_current, state="disabled")
        self.skip_btn.pack(side="left", fill="x", expand=True, padx=4, ipady=8)
        
        self.stop_btn = tk.Button(btn_frame, text="To'xtatish 🛑", bg=self.colors["slate_700"], fg="white", activebackground=self.colors["slate_700"], activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 10, "bold"), command=self.stop_automation, state="disabled")
        self.stop_btn.pack(side="left", fill="x", expand=True, padx=4, ipady=8)
        
        # 4. Stats Panel Card
        stats_card = self.create_card(left_frame, "Statistika va Natijalar (Stats)")
        stats_card.pack(fill="x", pady=5)
        
        # Progress Bar Frame
        prog_frame = tk.Frame(stats_card, bg="#1e293b")
        prog_frame.pack(fill="x", padx=12, pady=(2, 6))
        
        self.progress_bar = ttk.Progressbar(prog_frame, style="Horizontal.TProgressbar", orient="horizontal", mode="determinate")
        self.progress_bar.pack(fill="x")
        
        # Status Label on top
        status_lbl_frame = tk.Frame(stats_card, bg="#1e293b")
        status_lbl_frame.pack(fill="x", padx=12, pady=(0, 6))
        tk.Label(status_lbl_frame, text="Tizim holati:", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9)).pack(side="left")
        tk.Label(status_lbl_frame, textvariable=self.status_var, bg="#1e293b", fg="#10b981", font=("Segoe UI", 9, "bold")).pack(side="left", padx=5)
        
        self.mute_btn = tk.Button(status_lbl_frame, text="Ovoz: YOQILGAN 🔊", bg="#334155", fg="white", activebackground="#475569", activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 8, "bold"), command=self.toggle_mute)
        self.mute_btn.pack(side="right", padx=5)
        self.bind_hover(self.mute_btn, "#334155", "#475569")
        
        # Grid of Stats
        grid_frame = tk.Frame(stats_card, bg="#1e293b")
        grid_frame.pack(fill="x", padx=12, pady=(0, 10))
        
        # Row 1 of main counters
        self.create_stat_widget(grid_frame, "Yuklandi", self.total_var, "#f1f5f9").grid(row=0, column=0, padx=4, pady=4, sticky="ew")
        self.create_stat_widget(grid_frame, "Bajarildi", self.processed_var, "#e2e8f0").grid(row=0, column=1, padx=4, pady=4, sticky="ew")
        self.create_stat_widget(grid_frame, "Muvaffaqiyatli", self.success_var, "#10b981").grid(row=0, column=2, padx=4, pady=4, sticky="ew")
        self.create_stat_widget(grid_frame, "O'tkazildi (Skips)", self.skipped_var, "#fbbf24").grid(row=0, column=3, padx=4, pady=4, sticky="ew")
        self.create_stat_widget(grid_frame, "Xatoliklar", self.errors_var, "#f43f5e").grid(row=0, column=4, padx=4, pady=4, sticky="ew")
        
        # Skips detailed row
        detail_label_frame = tk.Frame(stats_card, bg="#1e293b")
        detail_label_frame.pack(fill="x", padx=12, pady=(2, 2))
        tk.Label(detail_label_frame, text="O'tkazib yuborilganlar tafsiloti (Skip Details):", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 8, "italic")).pack(anchor="w")
        
        detail_frame = tk.Frame(stats_card, bg="#1e293b")
        detail_frame.pack(fill="x", padx=12, pady=(0, 12))
        
        self.create_stat_widget(detail_frame, "Ko'chirib bo'lmaydigan", self.skip_kochirib_var, "#e2e8f0", size=10).grid(row=0, column=0, padx=2, pady=2, sticky="ew")
        self.create_stat_widget(detail_frame, "Hududda yo'q", self.skip_hudud_var, "#e2e8f0", size=10).grid(row=0, column=1, padx=2, pady=2, sticky="ew")
        self.create_stat_widget(detail_frame, "Joriyda mavjud", self.skip_joriy_var, "#e2e8f0", size=10).grid(row=0, column=2, padx=2, pady=2, sticky="ew")
        self.create_stat_widget(detail_frame, "Boshqa MFY", self.skip_boshqa_var, "#e2e8f0", size=10).grid(row=0, column=3, padx=2, pady=2, sticky="ew")
        
        # Grid weights
        for col in range(5):
            grid_frame.columnconfigure(col, weight=1)
        for col in range(4):
            detail_frame.columnconfigure(col, weight=1)

        # 4.5 Live Citizens Table Card (Replaces old simple layout for high visual interactivity)
        list_card = self.create_card(left_frame, "Fuqarolar Ro'yxati (Citizens List Grid)")
        list_card.pack(fill="both", expand=True, pady=5)
        
        table_frame = tk.Frame(list_card, bg="#1e293b")
        table_frame.pack(fill="both", expand=True, padx=12, pady=(2, 10))
        
        # Treeview Table
        columns = ("tr", "fio", "jshshir", "sana", "natija")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=8)
        
        self.tree.heading("tr", text="№")
        self.tree.heading("fio", text="F.I.O")
        self.tree.heading("jshshir", text="JSHSHIR (PINFL)")
        self.tree.heading("sana", text="Tug'ilgan sana")
        self.tree.heading("natija", text="Natija (Status)")
        
        self.tree.column("tr", width=40, minwidth=30, anchor="center")
        self.tree.column("fio", width=160, minwidth=100, anchor="w")
        self.tree.column("jshshir", width=120, minwidth=110, anchor="center")
        self.tree.column("sana", width=90, minwidth=80, anchor="center")
        self.tree.column("natija", width=160, minwidth=120, anchor="w")
        
        # Table tags configuration for custom coloring
        self.tree.tag_configure("normal", foreground="#f1f5f9", background="#1e293b")
        self.tree.tag_configure("invalid", foreground="#f87171", background="#2d1f1f")  # Soft red
        self.tree.tag_configure("success", foreground="#34d399", background="#1b2e24")  # Soft green
        self.tree.tag_configure("skipped", foreground="#fbbf24", background="#2b261d")  # Soft yellow
        self.tree.tag_configure("active", foreground="#22d3ee", background="#1d2d38")   # Soft cyan
        
        # Vertical scrollbar
        table_scroll = tk.Scrollbar(table_frame, command=self.tree.yview, troughcolor="#1e293b", bg="#334155")
        table_scroll.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=table_scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
            
        # 5. Active Citizen Tracker Card (Retained at the bottom for quick bold reference)
        active_card = self.create_card(left_frame, "Joriy Jarayon (Active Citizen)")
        active_card.pack(fill="x", pady=(5, 0))
        
        act_inner = tk.Frame(active_card, bg="#1e293b")
        act_inner.pack(fill="x", padx=12, pady=(5, 12))
        
        tk.Label(act_inner, text="F.I.O:", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", pady=2)
        tk.Label(act_inner, textvariable=self.act_fio_var, bg="#1e293b", fg="white", font=("Segoe UI", 10, "bold"), anchor="w").grid(row=0, column=1, sticky="w", padx=10, pady=2)
        
        tk.Label(act_inner, text="JSHSHIR (PINFL):", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", pady=2)
        tk.Label(act_inner, textvariable=self.act_jshshir_var, bg="#1e293b", fg="white", font=("Segoe UI", 9, "bold"), anchor="w").grid(row=1, column=1, sticky="w", padx=10, pady=2)
        
        tk.Label(act_inner, text="Tug'ilgan sana:", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9)).grid(row=2, column=0, sticky="w", pady=2)
        tk.Label(act_inner, textvariable=self.act_sana_var, bg="#1e293b", fg="white", font=("Segoe UI", 9, "bold"), anchor="w").grid(row=2, column=1, sticky="w", padx=10, pady=2)
        
        tk.Label(act_inner, text="Holat (Step):", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9)).grid(row=3, column=0, sticky="w", pady=2)
        tk.Label(act_inner, textvariable=self.act_status_var, bg="#1e293b", fg="#3b82f6", font=("Segoe UI", 10, "bold"), anchor="w").grid(row=3, column=1, sticky="w", padx=10, pady=2)
        
        act_inner.columnconfigure(1, weight=1)
        
        # ------------------ RIGHT COLUMN WIDGETS ------------------
        
        # Live Console Card
        log_card = tk.Frame(right_frame, bg="#1e293b", bd=0, highlightthickness=1, highlightbackground="#334155")
        log_card.pack(fill="both", expand=True)
        
        # Title bar inside log card
        log_title_frame = tk.Frame(log_card, bg="#1e293b")
        log_title_frame.pack(fill="x", padx=12, pady=(10, 5))
        
        tk.Label(log_title_frame, text="TIZIM JURNALI (LIVE LOGS)", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9, "bold")).pack(side="left")
        
        # Log console text widget
        text_frame = tk.Frame(log_card, bg="#020617")
        text_frame.pack(fill="both", expand=True, padx=12, pady=(2, 10))
        
        self.log_text = tk.Text(text_frame, bg="#020617", fg="#f1f5f9", font=("Consolas", 9), wrap="word", state="disabled", bd=0, highlightthickness=0)
        self.log_text.pack(side="left", fill="both", expand=True, padx=(5, 0), pady=5)
        
        scrollbar = tk.Scrollbar(text_frame, command=self.log_text.yview, troughcolor="#020617", bg="#1e293b", bd=0)
        scrollbar.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        # Text Tag colors
        self.log_text.tag_config("info", foreground="#60a5fa")     # Blue
        self.log_text.tag_config("success", foreground="#34d399")  # Green
        self.log_text.tag_config("warning", foreground="#fbbf24")  # Yellow/Amber
        self.log_text.tag_config("error", foreground="#f87171")    # Red
        self.log_text.tag_config("system", foreground="#22d3ee")   # Cyan
        
        # Logs Bottom Panel (Clear console, Open results folder)
        log_ctrl_frame = tk.Frame(log_card, bg="#1e293b")
        log_ctrl_frame.pack(fill="x", padx=12, pady=(0, 10))
        
        clear_btn = tk.Button(log_ctrl_frame, text="Jurnalni tozalash", bg="#334155", fg="white", activebackground="#475569", activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 9), command=self.clear_logs)
        clear_btn.pack(side="left", ipadx=10, ipady=4)
        self.bind_hover(clear_btn, "#334155", "#475569")
        
        open_folder_btn = tk.Button(log_ctrl_frame, text="Natijalar papkasini ochish 📂", bg=self.colors["indigo"], fg="white", activebackground=self.colors["indigo_hover"], activeforeground="white", relief="flat", bd=0, font=("Segoe UI", 9), command=self.open_results_folder)
        open_folder_btn.pack(side="right", ipadx=10, ipady=4)
        self.bind_hover(open_folder_btn, self.colors["indigo"], self.colors["indigo_hover"])

    def create_stat_widget(self, parent, label, variable, color, size=11):
        frame = tk.Frame(parent, bg="#0f172a", bd=0, highlightthickness=1, highlightbackground="#334155")
        
        val_lbl = tk.Label(frame, textvariable=variable, bg="#0f172a", fg=color, font=("Segoe UI", 16, "bold"))
        val_lbl.pack(pady=(6, 1))
        
        lbl_lbl = tk.Label(frame, text=label.upper(), bg="#0f172a", fg="#94a3b8", font=("Segoe UI", size - 3, "bold"))
        lbl_lbl.pack(pady=(1, 6))
        
        return frame

    # ------------------ EVENT HANDLERS & CALLBACKS ------------------
    
    def on_speed_change(self, val):
        self.speed_label.configure(text=f"Tezlik: {int(float(val))}%")

    def gui_log(self, msg, level="info"):
        timestamp = time.strftime("%H:%M:%S")
        full_msg = f"[{timestamp}] {msg}\n"
        
        def append():
            self.log_text.configure(state="normal")
            self.log_text.insert("end", full_msg, level)
            self.log_text.configure(state="disabled")
            self.log_text.see("end")
            
        self.root.after(0, append)

    def clear_logs(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
        self.gui_log("Konsol jurnali tozalandi.", "system")

    def open_results_folder(self):
        try:
            os.startfile(os.getcwd())
        except Exception as e:
            self.gui_log(f"Papkani ochishda xato: {e}", "error")

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="Excel fuqarolar ro'yxatini tanlang",
            filetypes=[("Excel Files", "*.xlsx;*.xls"), ("CSV Files", "*.csv"), ("Barcha fayllar", "*.*")]
        )
        if path:
            self.file_path_var.set(path)
            self.update_loaded_count()

    def populate_table(self, citizens):
        # Clear table
        for item in self.tree.get_children():
            self.tree.delete(item)
            
        for idx, f in enumerate(citizens, 1):
            tag = "normal"
            natija_text = "Navbatda..."
            
            # Validation precheck
            is_valid = True
            reasons = []
            
            # 1. 14 digits length check
            if len(f.jshshir) != 14 or not f.jshshir.isdigit():
                is_valid = False
                reasons.append("JSHSHIR 14 ta raqam bo'lishi shart")
                
            # 2. Duplicate check
            occ = sum(1 for c in citizens if c.jshshir == f.jshshir)
            if occ > 1:
                # find the first index of this JSHSHIR
                first_idx = next(i for i, c in enumerate(citizens) if c.jshshir == f.jshshir)
                if citizens.index(f) != first_idx:
                    is_valid = False
                    reasons.append("Dublikat (Takroriy)")
                    
            if not is_valid:
                tag = "invalid"
                natija_text = "⚠️ XATO: " + ", ".join(reasons)
                
            self.tree.insert("", "end", iid=str(idx-1), values=(idx, f.ism_familiya, f.jshshir, f.tugilgan_sana, natija_text), tags=(tag,))

    def update_loaded_count(self):
        path = self.file_path_var.get()
        if os.path.exists(path):
            try:
                fuqarolar = fuqarolarni_yukla(path)
                self.total_var.set(len(fuqarolar))
                
                # Fill interactive table grid
                self.populate_table(fuqarolar)
                
                # Report validation status
                invalid_count = sum(1 for item in self.tree.get_children() if "invalid" in self.tree.item(item)["tags"])
                if invalid_count > 0:
                    self.gui_log(f"📋 '{os.path.basename(path)}' yuklandi. Jami: {len(fuqarolar)} ta. ⚠️ E'TIBOR: {invalid_count} ta qatorda xatoliklar aniqlandi (Jadvalda qizil rangda)!", "warning")
                    try:
                        import winsound
                        winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
                    except Exception:
                        pass
                else:
                    self.gui_log(f"📋 '{os.path.basename(path)}' faylidan {len(fuqarolar)} ta fuqaro topildi. Barcha ma'lumotlar to'g'ri (Valid) ✅", "success")
            except Exception as e:
                self.total_var.set(0)
                self.gui_log(f"⚠️ Excel faylini o'qishda xatolik: {e}", "error")
        else:
            self.total_var.set(0)
            self.gui_log(f"ℹ️ '{path}' fayli topilmadi. Tizimni boshlash uchun faylni tanlang.", "warning")

    def set_config_state(self, state):
        self.file_entry.configure(state=state)
        self.browse_btn.configure(state=state)
        self.url_entry.configure(state=state)

    def update_active_citizen(self, fuqaro: Fuqaro, idx: int, total: int):
        self.act_fio_var.set(fuqaro.ism_familiya)
        self.act_jshshir_var.set(fuqaro.jshshir)
        self.act_sana_var.set(fuqaro.tugilgan_sana)
        self.act_status_var.set("Kiritilmoqda...")
        self.status_var.set(f"Ishlamoqda ⚡ [{idx}/{total}]")

    def update_active_citizen_status(self, status):
        self.act_status_var.set(status)

    def update_tree_row(self, row_idx, status, tag):
        def update():
            try:
                vals = list(self.tree.item(str(row_idx))["values"])
                vals[4] = status
                self.tree.item(str(row_idx), values=vals, tags=(tag,))
                if tag == "active":
                    self.tree.selection_set(str(row_idx))
                    self.tree.see(str(row_idx))
            except Exception:
                pass
        self.root.after(0, update)

    def run_automation_with_list(self, fuqarolar_list):
        self.running = True
        self.pauza_active = False
        self.stop_requested = False
        self.skip_requested = False
        
        # Reset Stats
        self.processed_var.set(0)
        self.success_var.set(0)
        self.skipped_var.set(0)
        self.errors_var.set(0)
        self.skip_kochirib_var.set(0)
        self.skip_hudud_var.set(0)
        self.skip_joriy_var.set(0)
        self.skip_boshqa_var.set(0)
        self.progress_bar["value"] = 0
        
        # Refresh visual grid to show ONLY citizens we will execute
        self.populate_table(fuqarolar_list)
        self.total_var.set(len(fuqarolar_list))
        
        # Button States
        self.status_var.set("Ishlamoqda ⚡")
        self.set_config_state("disabled")
        self.start_btn.configure(state="disabled", bg=self.colors["slate_700"])
        self.retry_btn.configure(state="disabled", bg=self.colors["slate_700"])
        self.stop_btn.configure(state="normal", bg=self.colors["rose"])
        self.pause_btn.configure(state="normal", bg=self.colors["amber"], text="Pauza ⏸")
        self.skip_btn.configure(state="normal", bg=self.colors["blue"])
        
        # Bind hovers for active buttons
        self.bind_hover(self.stop_btn, self.colors["rose"], self.colors["rose_hover"])
        self.bind_hover(self.pause_btn, self.colors["amber"], self.colors["amber_hover"])
        self.bind_hover(self.skip_btn, self.colors["blue"], self.colors["blue_hover"])
        
        self.engine_thread = AutomationEngine(self, fuqarolar_list)
        self.engine_thread.start()

    def start_automation(self):
        if self.running:
            return
            
        path = self.file_path_var.get()
        if not os.path.exists(path):
            messagebox.showerror("Xato", f"Excel fayli topilmadi: {path}")
            return
            
        try:
            fuqarolar = fuqarolarni_yukla(path)
            if not fuqarolar:
                messagebox.showerror("Xato", "Faylda yaroqli fuqaro ma'lumotlari topilmadi!")
                return
        except Exception as e:
            messagebox.showerror("Xato", f"Excel o'qishda xato: {e}")
            return
            
        # Check validation errors in Table Grid
        invalid_items = [self.tree.item(item)["values"] for item in self.tree.get_children() if "invalid" in self.tree.item(item)["tags"]]
        if invalid_items:
            msg = f"Yuklangan ro'yxatda {len(invalid_items)} ta xatolik aniqlandi (JSHSHIR noto'g'ri yoki dublikat).\n\n"
            msg += "Ushbu xato qatorlarni o'tkazib yuborib, qolganlaridan boshlaymizmi?"
            if not messagebox.askyesno("Ma'lumotlarda xatolik", msg):
                return
                
            # Filter out invalid rows before running
            valid_fuqarolar = []
            for f in fuqarolar:
                is_valid = len(f.jshshir) == 14 and f.jshshir.isdigit()
                occ = sum(1 for c in fuqarolar if c.jshshir == f.jshshir)
                if occ > 1:
                    first_idx = next(i for i, c in enumerate(fuqarolar) if c.jshshir == f.jshshir)
                    if fuqarolar.index(f) != first_idx:
                        is_valid = False
                if is_valid:
                    valid_fuqarolar.append(f)
            fuqarolar = valid_fuqarolar
            
        self.run_automation_with_list(fuqarolar)

    def start_retry_automation(self):
        if self.running:
            return
            
        path = self.file_path_var.get()
        if not os.path.exists(path):
            messagebox.showerror("Xato", f"Excel fayli topilmadi: {path}")
            return
            
        if not os.path.exists(NATIJA_XLSX):
            messagebox.showinfo("Hisobot topilmadi", "Hali birorta ham hisobot yaratilmagan (natijalar_hisoboti.xlsx topilmadi). Barcha fuqarolar qayta ishlanadi.")
            self.start_automation()
            return
            
        try:
            self.gui_log("🔁 Qayta ishlash uchun xatolar va bajarilmagan qatorlar tekshirilmoqda...", "system")
            fuqarolar = fuqarolarni_yukla(path)
            
            # Read output reports
            df_res = pd.read_excel(NATIJA_XLSX, dtype=str)
            processed_jshshir = {}
            for _, row in df_res.iterrows():
                jsh = str(row.get("JSHSHIR (PNFL)", "")).strip()
                res = str(row.get("Natija", "")).strip()
                if jsh:
                    processed_jshshir[jsh] = res
                    
            failed_fuqarolar = []
            for f in fuqarolar:
                # check if JSHSHIR is valid first
                is_valid = len(f.jshshir) == 14 and f.jshshir.isdigit()
                occ = sum(1 for c in fuqarolar if c.jshshir == f.jshshir)
                if occ > 1:
                    first_idx = next(i for i, c in enumerate(fuqarolar) if c.jshshir == f.jshshir)
                    if fuqarolar.index(f) != first_idx:
                        is_valid = False
                        
                if is_valid:
                    res = processed_jshshir.get(f.jshshir)
                    # Retry if result is missing (not run) or is nomalum_holat (error)
                    if not res or res == Natija.NOMALUM.value:
                        failed_fuqarolar.append(f)
                        
            if not failed_fuqarolar:
                messagebox.showinfo("Tabriklaymiz 🎉", "Barcha fuqarolar muvaffaqiyatli yuklangan yoki skip qilingan. Qayta ishlanadigan xatoliklar topilmadi!")
                self.gui_log("✅ Qayta ishlanadigan xato/bajarilmagan qatorlar topilmadi.", "success")
                return
                
            msg = f"Tizimda {len(failed_fuqarolar)} ta xatolik yoki bajarilmay qolgan fuqaro aniqlandi.\n\nFaqat ularni qayta ishlashni boshlaymizmi?"
            if not messagebox.askyesno("Qayta ishlash", msg):
                return
                
            self.gui_log(f"🔁 Faqat xatolar qayta yuklanmoqda ({len(failed_fuqarolar)} ta)...", "warning")
            self.run_automation_with_list(failed_fuqarolar)
            
        except Exception as e:
            messagebox.showerror("Xato", f"Xatolarni filtrlashda xato: {e}")
            self.gui_log(f"❌ Xatolarni saralashda xato: {e}", "error")

    def toggle_pauza(self):
        if not self.running:
            return
        self.pauza_active = not self.pauza_active
        if self.pauza_active:
            self.status_var.set("Pauzada ⏸")
            self.pause_btn.configure(text="Davom ettirish ▶", bg=self.colors["emerald"])
            self.bind_hover(self.pause_btn, self.colors["emerald"], self.colors["emerald_hover"])
            self.gui_log("⏸ Dastur vaqtinchalik pauzaga qo'yildi (F8).", "warning")
        else:
            self.status_var.set("Ishlamoqda ⚡")
            self.pause_btn.configure(text="Pauza ⏸", bg=self.colors["amber"])
            self.bind_hover(self.pause_btn, self.colors["amber"], self.colors["amber_hover"])
            self.gui_log("▶ Dastur davom ettirilmoqda.", "success")

    def toggle_mute(self):
        self.mute_sound = not self.mute_sound
        if self.mute_sound:
            self.mute_btn.configure(text="Ovoz: O'CHIQ 🔇", bg=self.colors["slate_700"])
            self.bind_hover(self.mute_btn, self.colors["slate_700"], self.colors["slate_800"])
            self.gui_log("🔇 Ovozli bildirishnomalar o'chirildi.", "warning")
        else:
            self.mute_btn.configure(text="Ovoz: YOQILGAN 🔊", bg="#334155")
            self.bind_hover(self.mute_btn, "#334155", "#475569")
            self.gui_log("🔊 Ovozli bildirishnomalar yoqildi.", "success")
            try:
                import winsound
                winsound.MessageBeep(winsound.MB_ICONASTERISK)
            except Exception:
                pass

    def skip_current(self):
        if not self.running:
            return
        self.skip_requested = True
        self.gui_log("⏭️ Keyingi fuqaroga majburiy o'tkazish yuborildi.", "info")

    def stop_automation(self):
        if not self.running:
            return
        if messagebox.askyesno("To'xtatish", "Haqiqatdan ham avtomatizatsiya jarayonini to'xtatmoqchimisiz?"):
            self.stop_requested = True
            self.gui_log("🛑 To'xtatish so'raldi. Brauzer yopilmoqda, bir oz kuting...", "warning")
            self.status_var.set("To'xtatilmoqda...")

    def on_automation_finished(self, msg=""):
        self.running = False
        self.status_var.set("Tayyor 🟢")
        self.set_config_state("normal")
        self.start_btn.configure(state="normal", bg=self.colors["emerald"])
        self.retry_btn.configure(state="normal", bg=self.colors["indigo"])
        self.stop_btn.configure(state="disabled", bg=self.colors["slate_700"])
        self.pause_btn.configure(state="disabled", bg=self.colors["slate_700"], text="Pauza ⏸")
        self.skip_btn.configure(state="disabled", bg=self.colors["slate_700"])
        
        # Unbind hovers for disabled buttons
        for btn in (self.stop_btn, self.pause_btn, self.skip_btn):
            btn.unbind("<Enter>")
            btn.unbind("<Leave>")
            
        self.bind_hover(self.start_btn, self.colors["emerald"], self.colors["emerald_hover"])
        self.bind_hover(self.retry_btn, self.colors["indigo"], self.colors["indigo_hover"])
        
        self.act_fio_var.set("-")
        self.act_jshshir_var.set("-")
        self.act_sana_var.set("-")
        self.act_status_var.set("-")
        
        # Reload full list view in grid
        self.update_loaded_count()
        
        if msg:
            messagebox.showinfo("Dastur yakunlandi", msg)

    # Global Hotkeys
    def setup_hotkeys(self):
        if PYNPUT_BOR:
            self.listener = _kb.Listener(on_press=self.on_press, on_release=self.on_release)
            self.listener.daemon = True
            self.listener.start()
            self.gui_log("⌨️ Global klaviatura listeneri yoqilgan: F8 (Pauza), Ctrl+1 (Sekin), Ctrl+2 (Tez)", "system")
        else:
            self.gui_log("ℹ️ 'pynput' o'rnatilmagan. Global tugmalar (F8, Ctrl+1, Ctrl+2) ishlamaydi.", "warning")

    def on_press(self, key):
        try:
            if key in (_kb.Key.ctrl_l, _kb.Key.ctrl_r):
                self._ctrl_pressed = True
                return
            if key == _kb.Key.f8:
                self.root.after(0, self.toggle_pauza)
                return
            ch = getattr(key, "char", None)
            if self._ctrl_pressed:
                if ch in ("1",):
                    self.root.after(0, self.sekinlat)
                elif ch in ("2",):
                    self.root.after(0, self.tezlat)
        except Exception:
            pass

    def on_release(self, key):
        if key in (_kb.Key.ctrl_l, _kb.Key.ctrl_r):
            self._ctrl_pressed = False

    def sekinlat(self):
        val = max(TEZLIK_MIN, self.tezlik_var.get() - TEZLIK_QADAM)
        self.tezlik_var.set(val)
        self.on_speed_change(val)
        self.gui_log(f"🐢 Tezlik pasaytirildi: {val}%", "info")

    def tezlat(self):
        val = min(TEZLIK_MAX, self.tezlik_var.get() + TEZLIK_QADAM)
        self.tezlik_var.set(val)
        self.on_speed_change(val)
        self.gui_log(f"🐇 Tezlik oshirildi: {val}%", "info")

    def on_close(self):
        if self.running:
            if messagebox.askyesno("Dastur ishlamoqda", "Dastur faol ishlamoqda. Chindan ham o'chirib chiqib ketmoqchimisiz?"):
                self.stop_requested = True
                if self.engine_thread and self.engine_thread.driver:
                    try:
                        self.engine_thread.driver.quit()
                    except Exception:
                        pass
                self.root.destroy()
        else:
            self.root.destroy()

def main():
    root = tk.Tk()
    app = SysOneGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()
