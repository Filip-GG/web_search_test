# -*- coding: utf-8 -*-
"""
Автоматизация сценария покупки на https://www.saucedemo.com/

Сценарий:
 1.  Авторизация.
 2.  Добавление нескольких товаров в корзину.
 3.  Считывание информации о товарах (наименование, описание, цена)
     во внутреннюю структуру данных.
 4.  Удаление одного товара из структуры данных (без действий на сайте).
 5.  Переход в корзину.
 6.  Синхронизация корзины со структурой данных (удаление лишнего товара).
 7.  Checkout.
 8.  Заполнение формы покупателя.
 9.  Считывание Payment Information, Shipping Information, Tax, Total; Finish.
 10. Сохранение PDF заказа (печать страницы подтверждения в PDF —
     на сайте нет собственной кнопки "Generate PDF order").
 11. Сохранение итоговых данных в XLSX.
"""

import base64
import time
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

BASE_URL = "https://www.saucedemo.com/"
USERNAME = "standard_user"
PASSWORD = "secret_sauce"

# HEADLESS = False — браузер открывается видимым окном, можно наблюдать
# за выполнением. SLOW_MO — пауза в секундах после каждого шага (только
# в видимом режиме), чтобы действия было проще разглядеть.
HEADLESS = False
SLOW_MO = 2.0

# INTERACTIVE = True — товары для корзины (шаг 2) и товар для удаления
# (шаг 4) выбираются в консоли. False — используются списки ниже.
INTERACTIVE = True

# Значения по умолчанию для неинтерактивного режима
DEFAULT_PRODUCTS_TO_ADD = [
    "Sauce Labs Backpack",
    "Sauce Labs Bike Light",
    "Sauce Labs Bolt T-Shirt",
]
DEFAULT_PRODUCT_TO_REMOVE = "Sauce Labs Bike Light"

OUT_DIR = Path(__file__).parent
PDF_PATH = OUT_DIR / "order.pdf"
XLSX_PATH = OUT_DIR / "order.xlsx"


@dataclass
class Product:
    """Внутренняя структура данных для товара (шаг 3)."""
    name: str
    description: str
    price: str


def pause() -> None:
    """Пауза между шагами в видимом режиме, чтобы следить за выполнением."""
    if not HEADLESS and SLOW_MO > 0:
        time.sleep(SLOW_MO)


def make_driver() -> webdriver.Chrome:
    opts = Options()
    if HEADLESS:
        opts.add_argument("--headless=new")
    opts.add_argument("--window-size=1400,1000")
    opts.add_argument("--disable-gpu")
    # Убираем служебный шум Chrome в консоли (GCM DEPRECATED_ENDPOINT, TFLite и пр.)
    opts.add_argument("--log-level=3")
    opts.add_argument("--disable-background-networking")
    opts.add_experimental_option("excludeSwitches", ["enable-logging"])
    # Отключаем менеджер паролей Chrome, чтобы всплывающие окна не мешали
    opts.add_experimental_option(
        "prefs",
        {"credentials_enable_service": False, "profile.password_manager_enabled": False},
    )
    return webdriver.Chrome(options=opts)


def click_until(driver: webdriver.Chrome, locator: tuple[str, str],
                condition, description: str, attempts: int = 4,
                per_attempt_timeout: int = 5) -> None:
    """Кликает по элементу и ждёт наступления условия, повторяя при неудаче.

    В headless-Chrome клики по React-кнопкам saucedemo периодически
    «проглатываются» (нажатие происходит до навешивания обработчиков),
    поэтому одиночный click + wait ненадёжен.
    """
    for _ in range(attempts):
        element = WebDriverWait(driver, per_attempt_timeout).until(
            EC.presence_of_element_located(locator)
        )
        driver.execute_script("arguments[0].click();", element)
        try:
            WebDriverWait(driver, per_attempt_timeout).until(condition)
            return
        except TimeoutException:
            continue
    errors = [e.text for e in driver.find_elements(
        By.CSS_SELECTOR, "h3[data-test='error']")]
    raise RuntimeError(
        f"Не удалось выполнить действие: {description}; "
        f"url={driver.current_url}; ошибки на странице: {errors}"
    )


def login(driver: webdriver.Chrome, wait: WebDriverWait) -> None:
    """Шаг 1. Авторизация."""
    driver.get(BASE_URL)
    wait.until(EC.presence_of_element_located((By.ID, "user-name"))).send_keys(USERNAME)
    driver.find_element(By.ID, "password").send_keys(PASSWORD)
    click_until(
        driver, (By.ID, "login-button"),
        EC.presence_of_element_located((By.CLASS_NAME, "inventory_list")),
        "авторизация",
    )
    print("1. Авторизация выполнена")


def add_to_cart(driver: webdriver.Chrome, card) -> None:
    """Нажимает Add to cart и убеждается, что товар действительно добавлен.

    Клик, сделанный до того, как React навесил обработчики, «проглатывается»:
    кнопка нажимается, но состояние корзины не меняется. Поэтому после клика
    ждём, пока кнопка сменится на Remove, и при необходимости повторяем.
    """
    for _ in range(5):
        button = card.find_element(By.TAG_NAME, "button")
        if button.text.strip() == "Remove":
            return  # уже в корзине
        driver.execute_script("arguments[0].click();", button)
        try:
            WebDriverWait(driver, 3).until(
                lambda d: card.find_element(By.TAG_NAME, "button").text.strip()
                == "Remove"
            )
            return
        except TimeoutException:
            continue  # клик не сработал — пробуем ещё раз
    name = card.find_element(By.CLASS_NAME, "inventory_item_name").text
    raise RuntimeError(f"Не удалось добавить в корзину: {name}")


def read_catalog(driver: webdriver.Chrome) -> list[Product]:
    """Считывает весь каталог товаров со страницы inventory."""
    catalog: list[Product] = []
    for card in driver.find_elements(By.CLASS_NAME, "inventory_item"):
        catalog.append(Product(
            name=card.find_element(By.CLASS_NAME, "inventory_item_name").text,
            description=card.find_element(By.CLASS_NAME, "inventory_item_desc").text,
            price=card.find_element(By.CLASS_NAME, "inventory_item_price").text,
        ))
    return catalog


def parse_numbers(raw: str, max_n: int) -> list[int]:
    """Разбирает ввод вида «1 3 5» или «1,3,5» в список номеров (1-based)."""
    tokens = raw.replace(",", " ").split()
    numbers = []
    for token in tokens:
        if not token.isdigit() or not (1 <= int(token) <= max_n):
            raise ValueError(f"«{token}» — не номер из списка 1..{max_n}")
        if int(token) not in numbers:
            numbers.append(int(token))
    return numbers


def choose_products(catalog: list[Product]) -> tuple[list[str], str]:
    """Интерактивный выбор: какие товары добавить и какой затем удалить.

    Возвращает (список имён для добавления, имя товара для удаления на шаге 4).
    """
    print("\nКаталог товаров:")
    for i, p in enumerate(catalog, start=1):
        print(f"  {i}. {p.name} — {p.price}")

    while True:
        raw = input(
            "\nКакие товары добавить в корзину? Укажите номера через пробел "
            "или запятую (минимум 2, например: 1 2 3): "
        ).strip()
        try:
            chosen = parse_numbers(raw, len(catalog))
        except ValueError as e:
            print(f"Ошибка: {e}")
            continue
        if len(chosen) < 2:
            # Нужно минимум 2: один будет удалён на шаге 4, и в заказе
            # должен остаться хотя бы один товар
            print("Нужно выбрать минимум два товара.")
            continue
        break

    add_names = [catalog[i - 1].name for i in chosen]
    print("\nВ корзину будут добавлены:")
    for i, n in zip(chosen, add_names):
        print(f"  {i}. {n}")

    while True:
        raw = input(
            "\nКакой из них удалить на шаге 4? Укажите один номер "
            f"({', '.join(map(str, chosen))}): "
        ).strip()
        if raw.isdigit() and int(raw) in chosen:
            remove_name = catalog[int(raw) - 1].name
            break
        print(f"Ошибка: введите один номер из списка: {', '.join(map(str, chosen))}")

    print(f"Будет удалён: {remove_name}\n")
    return add_names, remove_name


def add_products_and_collect(driver: webdriver.Chrome, catalog: list[Product],
                             names_to_add: list[str]) -> list[Product]:
    """Шаги 2–3. Добавление выбранных товаров в корзину и сохранение их данных."""
    products: list[Product] = []
    by_name = {p.name: p for p in catalog}
    for card in driver.find_elements(By.CLASS_NAME, "inventory_item"):
        name = card.find_element(By.CLASS_NAME, "inventory_item_name").text
        if name not in names_to_add:
            continue
        add_to_cart(driver, card)
        products.append(by_name[name])
        print(f"2-3. В корзину добавлен: {name} ({by_name[name].price})")

    missing = set(names_to_add) - {p.name for p in products}
    if missing:
        raise RuntimeError(f"Товары не найдены на странице: {missing}")

    # Контрольная проверка: счётчик на иконке корзины равен числу товаров
    badge = driver.find_element(By.CLASS_NAME, "shopping_cart_badge").text
    if badge != str(len(products)):
        raise RuntimeError(
            f"Счётчик корзины ({badge}) не совпал с числом товаров ({len(products)})"
        )
    return products


def remove_cart_item_by_name(driver: webdriver.Chrome, name: str) -> None:
    """Нажимает Remove у позиции корзины с указанным именем и ждёт её исчезновения.

    Особенности headless-Chrome + React на saucedemo:
      * клик может «проглотиться», если обработчики ещё не навешаны, —
        поэтому клик повторяется, пока товар не исчезнет;
      * React переиспользует DOM-узлы при перерисовке списка, поэтому
        ждать staleness элемента или кликать по сохранённой ссылке нельзя —
        можно попасть по кнопке уже другого товара. Кнопка ищется по имени
        товара и кликается атомарно внутри одного JS-вызова.
    """
    js_click_remove = """
        const name = arguments[0];
        for (const item of document.querySelectorAll('.cart_item')) {
            const label = item.querySelector('.inventory_item_name');
            if (label && label.textContent.trim() === name) {
                const btn = item.querySelector('button');
                if (btn) { btn.click(); return true; }
            }
        }
        return false;
    """

    def cart_names() -> list[str]:
        return [
            el.text
            for el in driver.find_elements(By.CLASS_NAME, "inventory_item_name")
        ]

    for _ in range(5):
        if name not in cart_names():
            return  # товар удалён
        driver.execute_script(js_click_remove, name)
        try:
            WebDriverWait(driver, 3).until(lambda d: name not in cart_names())
            return
        except TimeoutException:
            continue  # клик не сработал — пробуем ещё раз
    raise RuntimeError(f"Не удалось удалить из корзины: {name}")


def sync_cart_with_data(driver: webdriver.Chrome, wait: WebDriverWait,
                        products: list[Product]) -> None:
    """Шаги 5–6. Переход в корзину и удаление товаров, которых нет в структуре."""
    click_until(
        driver, (By.CLASS_NAME, "shopping_cart_link"),
        EC.url_contains("cart.html"),
        "переход в корзину",
    )
    wait.until(EC.presence_of_element_located((By.CLASS_NAME, "cart_list")))
    print("5. Переход в корзину выполнен")

    kept_names = {p.name for p in products}
    cart_names_now = [
        el.text for el in driver.find_elements(By.CLASS_NAME, "inventory_item_name")
    ]
    for name in cart_names_now:
        if name not in kept_names:
            remove_cart_item_by_name(driver, name)
            print(f"6. Из корзины удалён: {name}")

    cart_names = {
        el.text for el in driver.find_elements(By.CLASS_NAME, "inventory_item_name")
    }
    if cart_names != kept_names:
        raise RuntimeError(
            f"Корзина не совпала со структурой данных: {cart_names} != {kept_names}"
        )
    print("6. Корзина приведена в соответствие со структурой данных")


def checkout(driver: webdriver.Chrome, wait: WebDriverWait) -> dict[str, str]:
    """Шаги 7–9. Checkout, заполнение формы, считывание информации о заказе."""
    click_until(
        driver, (By.ID, "checkout"),
        EC.presence_of_element_located((By.ID, "first-name")),
        "переход к форме checkout",
    )
    print("7. Checkout подтверждён")

    # Ввод в поля до навешивания React-обработчиков «проглатывается» так же,
    # как клики: текст виден в DOM, но состояние формы пустое, и Continue
    # отвечает «First Name is required». Обычный send_keys этим страдает даже
    # при повторе, поэтому значение выставляется нативным сеттером input.value
    # с последующим событием 'input' — его React обрабатывает всегда.
    js_set_value = """
        const [id, value] = arguments;
        const input = document.getElementById(id);
        const setter = Object.getOwnPropertyDescriptor(
            window.HTMLInputElement.prototype, 'value').set;
        setter.call(input, value);
        input.dispatchEvent(new Event('input', { bubbles: true }));
    """
    form_data = [("first-name", "Ivan"), ("last-name", "Petrov"),
                 ("postal-code", "123456")]
    for _ in range(5):
        for field_id, value in form_data:
            driver.execute_script(js_set_value, field_id, value)
        driver.execute_script(
            "document.getElementById('continue').click();")
        try:
            WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.CLASS_NAME, "summary_info"))
            )
            break
        except TimeoutException:
            continue  # осталась ошибка валидации — повторяем ввод
    else:
        errors = [e.text for e in driver.find_elements(
            By.CSS_SELECTOR, "h3[data-test='error']")]
        raise RuntimeError(f"Не удалось отправить форму checkout: {errors}")
    print("8. Форма покупателя заполнена")

    info = {
        "payment": driver.find_element(
            By.CSS_SELECTOR, '[data-test="payment-info-value"]').text,
        "shipping": driver.find_element(
            By.CSS_SELECTOR, '[data-test="shipping-info-value"]').text,
        "subtotal": driver.find_element(By.CLASS_NAME, "summary_subtotal_label").text,
        "tax": driver.find_element(By.CLASS_NAME, "summary_tax_label").text,
        "total": driver.find_element(By.CLASS_NAME, "summary_total_label").text,
    }
    print(f"9. Считано: {info}")
    return info


def finish_and_save_pdf(driver: webdriver.Chrome, wait: WebDriverWait) -> None:
    """Шаги 9 (Finish) – 10. Завершение заказа и сохранение PDF."""
    click_until(
        driver, (By.ID, "finish"),
        EC.presence_of_element_located((By.CLASS_NAME, "complete-header")),
        "завершение заказа (Finish)",
    )
    header = driver.find_element(By.CLASS_NAME, "complete-header").text
    print(f"9. Заказ завершён: «{header}»")

    # На saucedemo нет кнопки "Generate PDF order", поэтому сохраняем
    # страницу подтверждения заказа в PDF через CDP (печать в PDF).
    result = driver.execute_cdp_cmd("Page.printToPDF", {"printBackground": True})
    PDF_PATH.write_bytes(base64.b64decode(result["data"]))
    print(f"10. PDF сохранён: {PDF_PATH}")


def save_xlsx(products: list[Product], info: dict[str, str]) -> None:
    """Шаг 11. Сохранение итоговых данных в XLSX."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Order"

    title_font = Font(bold=True, size=14)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    section_font = Font(bold=True, size=12)
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "Заказ на saucedemo.com"
    ws["A1"].font = title_font
    ws.merge_cells("A1:C1")

    # --- Таблица товаров ---
    ws["A3"] = "Товары в заказе"
    ws["A3"].font = section_font
    ws.append([])  # строка 4 не используется, заголовки пишем явно

    header_row = 4
    for col, text in enumerate(["Наименование", "Описание", "Цена"], start=1):
        cell = ws.cell(row=header_row, column=col, value=text)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center")

    row = header_row + 1
    for p in products:
        for col, value in enumerate([p.name, p.description, p.price], start=1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=(col == 2))
        row += 1

    # --- Информация о заказе ---
    row += 1
    ws.cell(row=row, column=1, value="Информация о заказе").font = section_font
    row += 1

    order_rows = [
        ("Payment Information (платёж)", info["payment"]),
        ("Shipping Information (доставка)", info["shipping"]),
        ("Item total (стоимость без налога)", info["subtotal"]),
        ("Tax (налог)", info["tax"]),
        ("Total (итог с налогом)", info["total"]),
    ]
    for label, value in order_rows:
        label_cell = ws.cell(row=row, column=1, value=label)
        label_cell.font = Font(bold=True)
        label_cell.border = border
        value_cell = ws.cell(row=row, column=2, value=value)
        value_cell.border = border
        row += 1

    ws.column_dimensions[get_column_letter(1)].width = 34
    ws.column_dimensions[get_column_letter(2)].width = 60
    ws.column_dimensions[get_column_letter(3)].width = 12

    wb.save(XLSX_PATH)
    print(f"11. XLSX сохранён: {XLSX_PATH}")


def main() -> None:
    driver = make_driver()
    wait = WebDriverWait(driver, 15)
    try:
        login(driver, wait)
        pause()

        catalog = read_catalog(driver)
        if INTERACTIVE:
            names_to_add, name_to_remove = choose_products(catalog)
        else:
            names_to_add = DEFAULT_PRODUCTS_TO_ADD
            name_to_remove = DEFAULT_PRODUCT_TO_REMOVE

        products = add_products_and_collect(driver, catalog, names_to_add)
        pause()

        # Шаг 4. Удаляем один товар только из структуры данных
        products = [p for p in products if p.name != name_to_remove]
        print(f"4. Из структуры данных удалён: {name_to_remove}")

        sync_cart_with_data(driver, wait, products)
        pause()
        info = checkout(driver, wait)
        pause()
        finish_and_save_pdf(driver, wait)
        save_xlsx(products, info)
        print("Сценарий выполнен успешно")
        if not HEADLESS:
            input("Нажмите Enter, чтобы закрыть браузер...")
    finally:
        driver.quit()


if __name__ == "__main__":
    main()
