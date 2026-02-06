import os
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options

LOGIN_URL = "http://mrc.maceio.prodatamobility.com.br/xDefault.aspx"
REPORT_URL = "http://mrc.maceio.prodatamobility.com.br/Aut/ManagerReports/rc_GenericReport.aspx?RptId=352"

USERNAME = "silvio"
PASSWORD = "101317"

DOWNLOAD_DIR = Path(r"I:\sbtu\SBTU-DMTT\reportcenter")
LINES_DIR = Path(r"I:\sbtu\SBTU-DMTT\linhas")

DATE_RANGES = {
    2019: ("01/09/2019", "30/11/2019"),
    2025: ("01/09/2025", "30/11/2025"),
}


def wait_for_download(download_dir: Path, timeout: int = 90) -> Path:
    initial_files = set(download_dir.iterdir())
    start_time = time.time()

    while time.time() - start_time < timeout:
        current_files = set(download_dir.iterdir())
        new_files = [f for f in current_files - initial_files if f.is_file()]
        if new_files:
            downloaded = new_files[0]
            if downloaded.suffix == ".crdownload":
                time.sleep(1)
                continue
            for _ in range(10):
                size1 = downloaded.stat().st_size
                time.sleep(1)
                size2 = downloaded.stat().st_size
                if size1 == size2 and size1 > 0:
                    return downloaded
            return downloaded
        time.sleep(1)

    raise TimeoutError("Download nao concluido dentro do tempo limite.")


def load_lines(year: int) -> list[str]:
    file_path = LINES_DIR / f"linhas_unicas_{year}.xlsx"
    df = pd.read_excel(file_path, dtype={"linha": str})
    return df["linha"].fillna("").astype(str).str.zfill(4).tolist()


def login(driver: webdriver.Chrome) -> None:
    driver.get(LOGIN_URL)
    WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.ID, "ctl00_ContentPlaceHolder1_txtLogin"))
    ).send_keys(USERNAME)
    WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.ID, "ctl00_ContentPlaceHolder1_txtPassword"))
    ).send_keys(PASSWORD)
    WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.ID, "btnOk"))).click()
    WebDriverWait(driver, 15).until(EC.url_changes(LOGIN_URL))


def open_report(driver: webdriver.Chrome) -> None:
    driver.get(REPORT_URL)


def configure_report(driver: webdriver.Chrome) -> None:
    WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.ID, "btnAddAll_EMP"))
    ).click()


def set_filters(driver: webdriver.Chrome, line_code: str, date_start: str, date_end: str) -> None:
    date_ini = WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable(
            (By.ID, "ctl00_ContentPlaceHolder1_ucGridFilter_pnlControls_Filter_DATA_INI")
        )
    )
    date_ini.clear()
    date_ini.send_keys(date_start)

    date_fim = WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable(
            (By.ID, "ctl00_ContentPlaceHolder1_ucGridFilter_pnlControls_Filter_DATA_FIM")
        )
    )
    date_fim.clear()
    date_fim.send_keys(date_end)

    line_input = WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable(
            (By.ID, "ctl00_ContentPlaceHolder1_ucGridFilter_pnlControls_Filter_LINHA")
        )
    )
    line_input.clear()
    line_input.send_keys(str(line_code).zfill(4))


def export_pdf(driver: webdriver.Chrome) -> None:
    WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.ID, "ImgOptions"))).click()
    export_type = WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.ID, "ctl00_ContentPlaceHolder1_ddlExportType"))
    )
    export_type.send_keys("1")
    WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.ID, "btnOptions"))).click()


def generate_report(driver: webdriver.Chrome) -> None:
    WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.ID, "ctl00_ContentPlaceHolder1_ucGridFilter_btnFilter"))
    ).click()
    WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.ID, "btnOk"))).click()

    WebDriverWait(driver, 300).until(
        EC.presence_of_element_located((By.XPATH, "//span[text()='Pronto']"))
    ).click()

    download_link = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.LINK_TEXT, "Download"))
    )
    download_link.click()


def build_driver(download_dir: Path) -> webdriver.Chrome:
    download_dir.mkdir(parents=True, exist_ok=True)

    chrome_options = Options()
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option("useAutomationExtension", False)

    prefs = {
        "download.default_directory": str(download_dir),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": False,
        "safebrowsing.disable_download_protection": True,
        "safebrowsing.malware_enabled": False,
        "profile.default_content_settings.popups": 0,
        "profile.default_content_setting_values.automatic_downloads": 1,
        "profile.default_content_setting_values.notifications": 2,
    }
    chrome_options.add_experimental_option("prefs", prefs)

    chrome_options.add_argument("--disable-web-security")
    chrome_options.add_argument("--allow-running-insecure-content")
    chrome_options.add_argument("--ignore-certificate-errors")
    chrome_options.add_argument("--allow-insecure-localhost")
    chrome_options.add_argument("--disable-features=SafeBrowsingEnhancedProtection")
    chrome_options.add_argument("--unsafely-treat-insecure-origin-as-secure=http://mrc.maceio.prodatamobility.com.br")
    chrome_options.add_argument("--start-maximized")
    chrome_options.add_argument("--disable-notifications")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=chrome_options)

    driver.command_executor._commands["send_command"] = (
        "POST",
        "/session/$sessionId/chromium/send_command",
    )
    params = {
        "cmd": "Page.setDownloadBehavior",
        "params": {"behavior": "allow", "downloadPath": str(download_dir)},
    }
    driver.execute("send_command", params)

    return driver


def main() -> None:
    driver = build_driver(DOWNLOAD_DIR)
    try:
        print("Iniciando automacao do relatorio 352...")
        login(driver)
        print("Login realizado com sucesso.")

        for year, (date_start, date_end) in DATE_RANGES.items():
            lines = load_lines(year)
            print(f"Processando {len(lines)} linhas de {year} ({date_start} a {date_end})...")

            for line_code in lines:
                print(f"Linha {line_code}: gerando relatorio...")
                open_report(driver)
                configure_report(driver)
                set_filters(driver, line_code, date_start, date_end)
                export_pdf(driver)
                generate_report(driver)

                downloaded_file = wait_for_download(DOWNLOAD_DIR)
                name_date_start = datetime.strptime(date_start, "%d/%m/%Y").strftime("%d%m%Y")
                name_date_end = datetime.strptime(date_end, "%d/%m/%Y").strftime("%d%m%Y")
                padded_line = str(line_code).zfill(4)
                ext = downloaded_file.suffix.lower() if downloaded_file.suffix else ".pdf"
                new_name = f"{padded_line}_{name_date_start}_{name_date_end}{ext}"
                target_path = DOWNLOAD_DIR / new_name
                os.replace(downloaded_file, target_path)
                print(f"Arquivo baixado: {target_path}")

    finally:
        driver.quit()


if __name__ == "__main__":
    main()
