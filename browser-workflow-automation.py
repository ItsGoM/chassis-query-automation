
"""
Refactored automation script.

Improvements:
- main() entry point
- Type hints
- Docstrings
- Logging
- Constants
- try/finally cleanup
"""

import logging
import re
import time
from typing import Optional

import openpyxl
from selenium import webdriver
from selenium.common.exceptions import NoSuchElementException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait

# ==========================
# Configuration
# ==========================
SPREADSHEET_PATH = r"C:\SEU_CAMINHO\arquivo.xlsx"
SYSTEM_URL = "https://example.com"

SAVE_EVERY = 10
MAX_RETRY = 3

CHASSIS_COLUMN = "C"
STATUS_COLUMN = "H"

logging.basicConfig(
    level=logging.INFO,
    format="[%(levelname)s] %(message)s"
)


def normalize_chassis(chassis: Optional[str]) -> str:
    """Normalize the chassis value read from Excel."""
    return "" if chassis is None else str(chassis).strip()


def start_driver() -> tuple[webdriver.Chrome, WebDriverWait]:
    """Start Selenium using an existing Chrome debugging session."""
    options = webdriver.ChromeOptions()
    options.add_experimental_option(
        "debuggerAddress",
        "127.0.0.1:9222"
    )
    driver = webdriver.Chrome(options=options)
    return driver, WebDriverWait(driver, 20)


def reset_search_flow(driver: webdriver.Chrome,
                      wait: WebDriverWait) -> None:
    """Return the system to the initial search state."""
    wait.until(
        EC.element_to_be_clickable((By.ID, "ctl00_img_Atendimento"))
    ).click()

    wait.until(
        EC.element_to_be_clickable(
            (By.ID, "ctl00_Conteudo_btnBuscaAvancada")
        )
    ).click()

    wait.until(
        EC.presence_of_element_located(
            (By.ID, "ctl00_Conteudo_edtContextoBusca")
        )
    )

    Select(
        wait.until(
            EC.presence_of_element_located(
                (By.ID, "ctl00_Conteudo_cbxCriterioBusca")
            )
        )
    ).select_by_value("CH")


def extract_links_quantity(text: str) -> Optional[int]:
    """Extract total matches from result text."""
    try:
        part = text.split("de")[1]
        return int(re.search(r"\d+", part).group())
    except (IndexError, AttributeError, ValueError):
        return None


def search_chassis(driver: webdriver.Chrome,
                   wait: WebDriverWait,
                   chassis: str) -> str:
    """Search a chassis and return its status."""
    for _ in range(3):
        try:
            reset_search_flow(driver, wait)

            field = wait.until(
                EC.element_to_be_clickable(
                    (By.ID, "ctl00_Conteudo_edtContextoBusca")
                )
            )

            button = wait.until(
                EC.element_to_be_clickable(
                    (By.ID, "ctl00_Conteudo_btnBuscar")
                )
            )

            field.clear()
            field.send_keys(chassis)
            button.click()

            try:
                error = driver.find_element(
                    By.ID,
                    "ctl00_Conteudo_lblErro"
                ).text

                if "Nenhum registro" in error:
                    time.sleep(1)
                    continue

            except NoSuchElementException:
                pass

            wait.until(
                EC.presence_of_element_located(
                    (By.ID, "ctl00_Conteudo_lblResultado")
                )
            )

            result = driver.find_element(
                By.ID,
                "ctl00_Conteudo_lblResultado"
            ).text

            quantity = extract_links_quantity(result)

            if quantity is None:
                return "erro_consulta"

            return "1 vínculo" if quantity == 1 else "mais de 1"

        except Exception:
            time.sleep(1)

    return "erro_consulta"


def main() -> None:
    """Main application entry point."""
    workbook = openpyxl.load_workbook(SPREADSHEET_PATH)
    sheet = workbook.active

    driver, wait = start_driver()
    driver.get(SYSTEM_URL)

    try:
        for row in range(2, sheet.max_row + 1):

            current = sheet[f"{STATUS_COLUMN}{row}"].value

            if current in {
                "1 vínculo",
                "mais de 1",
                "erro_consulta"
            }:
                continue

            chassis = normalize_chassis(
                sheet[f"{CHASSIS_COLUMN}{row}"].value
            )

            if not chassis:
                continue

            for attempt in range(1, MAX_RETRY + 1):
                try:
                    status = search_chassis(
                        driver,
                        wait,
                        chassis
                    )

                    sheet[f"{STATUS_COLUMN}{row}"] = status
                    break

                except Exception as exc:
                    logging.warning(
                        "Row %s | Attempt %s | %s",
                        row,
                        attempt,
                        exc
                    )
                    time.sleep(2)
            else:
                sheet[f"{STATUS_COLUMN}{row}"] = "erro"

            if row % SAVE_EVERY == 0:
                workbook.save(SPREADSHEET_PATH)
                logging.info(
                    "Spreadsheet saved up to row %s",
                    row
                )

    finally:
        workbook.save(SPREADSHEET_PATH)
        driver.quit()
        logging.info("Process completed successfully.")


if __name__ == "__main__":
    main()
