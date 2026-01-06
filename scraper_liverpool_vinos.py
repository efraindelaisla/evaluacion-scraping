import os
import re
import time
import sys
from decimal import Decimal, InvalidOperation

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from openpyxl import Workbook
from openpyxl.utils import get_column_letter


# =========================
# BASE DIR (PY vs EXE)
# =========================
def get_base_dir() -> str:
    # Cuando corre como .exe (PyInstaller)
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    # Cuando corre como .py normal
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = get_base_dir()

# =========================
# RUTAS / URLS
# =========================
CHROMEDRIVER_PATH = os.path.join(BASE_DIR, "drivers", "chromedriver-win64", "chromedriver.exe")

HOME_URL = "https://www.liverpool.com.mx/"
URL_TINTOS = "https://www.liverpool.com.mx/tienda/tinto/cat1100817"
CATEGORIA = "Vinos > Tintos"

OUT_DIR = os.path.join(BASE_DIR, "outputs")
os.makedirs(OUT_DIR, exist_ok=True)
OUT_XLSX = os.path.join(OUT_DIR, "top5_vinos_tintos_liverpool.xlsx")

SHOW_SECONDS = 3


# =========================
# PARSEO PRECIO
# =========================
def parse_max_price(text: str):
    matches = re.findall(r"\$\s*[\d,]+(?:\.\d{2})?", text)
    if not matches:
        return None, None

    vals = []
    for m in matches:
        s = m.replace("$", "").replace(" ", "").strip()

        if "." in s:
            num = s.replace(",", "")
        else:
            parts = s.split(",")

            # Miles normal: 33,000 -> 33000.00
            if len(parts) >= 2 and len(parts[-1]) == 3:
                digits = "".join(parts)
                num = digits + ".00"
            else:
                # Centavos pegados: 33,00000 -> 33000.00 / 1,12500 -> 1125.00 / etc.
                digits = "".join(parts)
                if len(digits) <= 3:
                    num = digits + ".00"
                else:
                    num = digits[:-2] + "." + digits[-2:]

        try:
            vals.append(Decimal(num))
        except InvalidOperation:
            continue

    if not vals:
        return None, None

    mx = max(vals)
    return mx, f"{mx:.2f}"


# =========================
# HELPERS SELENIUM
# =========================
def pick_text(card, css_list):
    for css in css_list:
        try:
            el = card.find_element(By.CSS_SELECTOR, css)
            t = (el.text or "").strip()
            if t:
                return t
        except Exception:
            pass
    return ""


def try_click(driver, xpaths, timeout=6):
    end = time.time() + timeout
    while time.time() < end:
        for xp in xpaths:
            try:
                el = driver.find_element(By.XPATH, xp)
                if el.is_displayed() and el.is_enabled():
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                    time.sleep(0.3)
                    el.click()
                    return True
            except Exception:
                pass
        time.sleep(0.4)
    return False


def close_cookies_if_any(driver):
    xps = [
        "//button[contains(.,'Aceptar')]",
        "//button[contains(.,'ACEPTAR')]",
        "//button[contains(.,'Entendido')]",
        "//button[contains(.,'Aceptar todas')]",
        "//button[contains(.,'Aceptar todo')]",
    ]
    try_click(driver, xps, timeout=3)


def open_menu_and_go_to_tintos(driver, wait):
    print("1) Abriendo HOME...")
    driver.get(HOME_URL)
    wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
    time.sleep(SHOW_SECONDS)

    close_cookies_if_any(driver)

    print("2) Abriendo menú de categorías (hamburguesa)...")
    menu_xps = [
        "//button[contains(@aria-label,'Menú') or contains(@aria-label,'menu') or contains(@aria-label,'Menu')]",
        "//button[contains(@class,'menu') or contains(@class,'hamburger')]",
        "//*[name()='svg' and (@aria-label='menu' or @aria-label='Menú')]/ancestor::button",
    ]
    opened = try_click(driver, menu_xps, timeout=8)
    time.sleep(SHOW_SECONDS)

    if not opened:
        print("   (No pude abrir el menú; seguiré con URL directa de Tintos.)")
        driver.get(URL_TINTOS)
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        time.sleep(SHOW_SECONDS)
        return

    print("3) Click en 'Vinos y Gourmet'...")
    vinos_gourmet_xps = [
        "//a[normalize-space()='Vinos y Gourmet']",
        "//span[normalize-space()='Vinos y Gourmet']/ancestor::a",
        "//div[normalize-space()='Vinos y Gourmet']",
        "//span[normalize-space()='Vinos y Gourmet']",
    ]
    vg = try_click(driver, vinos_gourmet_xps, timeout=8)
    time.sleep(SHOW_SECONDS)

    if not vg:
        print("   (No encontré 'Vinos y Gourmet' en el menú; usaré URL directa de Tintos.)")
        driver.get(URL_TINTOS)
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        time.sleep(SHOW_SECONDS)
        return

    print("4) Click en 'Tinto' dentro de Vinos...")
    tinto_xps = [
        "//a[normalize-space()='Tinto']",
        "//span[normalize-space()='Tinto']/ancestor::a",
        "//div[normalize-space()='Tinto']",
        "//span[normalize-space()='Tinto']",
    ]
    ok = try_click(driver, tinto_xps, timeout=10)
    time.sleep(SHOW_SECONDS)

    if not ok:
        print("   (No pude clickear 'Tinto'; usaré URL directa de Tintos.)")
        driver.get(URL_TINTOS)
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        time.sleep(SHOW_SECONDS)
        return

    if "cat1100817" not in driver.current_url:
        driver.get(URL_TINTOS)
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        time.sleep(SHOW_SECONDS)


def scrape_cards_on_current_page(driver):
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight * 0.7);")
    time.sleep(1.0)
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(0.5)

    cards = driver.find_elements(By.CSS_SELECTOR, "li.m-product__card")

    brand_css = [
        ".a-card-brand", ".a-product__information--brand", ".a-card__brand",
        ".m-card__brand", "p.a-card-brand"
    ]
    name_css = [
        ".a-card-description", ".a-product__information--title", ".a-card__productName",
        ".m-card__description", "h3", "p"
    ]

    rows = []
    for card in cards:
        raw = (card.text or "").strip()
        if not raw:
            continue

        marca = pick_text(card, brand_css)
        nombre = pick_text(card, name_css)

        if not nombre:
            lines = [ln.strip() for ln in raw.split("\n") if ln.strip()]
            lines_wo_prices = [ln for ln in lines if "$" not in ln]
            if lines_wo_prices:
                nombre = max(lines_wo_prices, key=len)

        precio_dec, precio_str = parse_max_price(raw)
        if precio_dec is None:
            continue

        rows.append({
            "Categoria": CATEGORIA,
            "Nombre": nombre,
            "Marca": marca,
            "PrecioDec": precio_dec,
            "PrecioStr": precio_str,
        })

    return rows


def go_to_page_number(driver, page_num: int) -> bool:
    try:
        target = str(page_num)
        el = driver.find_element(
            By.XPATH,
            f"//a[normalize-space()='{target}'] | //button[normalize-space()='{target}']"
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        time.sleep(0.6)
        el.click()
        return True
    except Exception:
        return False


# =========================
# MAIN
# =========================
def main():
    # Validación rápida del driver
    if not os.path.exists(CHROMEDRIVER_PATH):
        raise FileNotFoundError(
            f"No encuentro chromedriver.exe en:\n{CHROMEDRIVER_PATH}\n\n"
            f"Asegúrate de tener:\n"
            f"{os.path.join(BASE_DIR,'drivers','chromedriver-win64','chromedriver.exe')}"
        )

    print("INICIO: Todo-en-uno (Home -> Categorías -> Tintos -> Top5 -> Excel)")

    options = Options()
    options.add_argument("--start-maximized")

    driver = webdriver.Chrome(executable_path=CHROMEDRIVER_PATH, options=options)
    wait = WebDriverWait(driver, 25)

    open_menu_and_go_to_tintos(driver, wait)

    wait.until(EC.presence_of_all_elements_located((By.CSS_SELECTOR, "li.m-product__card")))
    time.sleep(1.0)

    all_rows = []
    page_num = 1

    while True:
        rows = scrape_cards_on_current_page(driver)
        print(f"Página {page_num}: productos con precio = {len(rows)}")
        all_rows.extend(rows)

        next_page = page_num + 1
        if not go_to_page_number(driver, next_page):
            break

        page_num = next_page
        time.sleep(2.0)
        wait.until(EC.presence_of_all_elements_located((By.CSS_SELECTOR, "li.m-product__card")))
        time.sleep(1.0)

    driver.quit()

    if not all_rows:
        raise RuntimeError("No se extrajo ningún producto con precio.")

    # Dedupe (Marca, Nombre, Precio)
    seen = set()
    unique = []
    for r in all_rows:
        key = (r["Marca"], r["Nombre"], str(r["PrecioDec"]))
        if key not in seen:
            seen.add(key)
            unique.append(r)

    unique.sort(key=lambda x: x["PrecioDec"], reverse=True)
    top5 = unique[:5]

    wb = Workbook()
    ws = wb.active
    ws.title = "Top5"
    headers = ["Categoría", "Nombre", "Marca", "Precio", "Posición"]
    ws.append(headers)

    for pos, r in enumerate(top5, start=1):
        ws.append([r["Categoria"], r["Nombre"], r["Marca"], float(r["PrecioDec"]), pos])

    for cell in ws["D"][1:]:
        cell.number_format = "#,##0.00"

    ws.column_dimensions[get_column_letter(1)].width = 18
    ws.column_dimensions[get_column_letter(2)].width = 55
    ws.column_dimensions[get_column_letter(3)].width = 25
    ws.column_dimensions[get_column_letter(4)].width = 14
    ws.column_dimensions[get_column_letter(5)].width = 10

    wb.save(OUT_XLSX)

    print("\nTOP 5 (más caros):")
    for i, r in enumerate(top5, start=1):
        print(f"{i}. {r['Marca']} | {r['Nombre']} | ${r['PrecioStr']}")

    print("\nArchivo generado:", OUT_XLSX)
    print("FIN")


if __name__ == "__main__":
    main()
