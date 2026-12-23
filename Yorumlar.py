import csv
from importlib import import_module
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from urllib.parse import urljoin

try:
    pd = import_module("pandas")
except ImportError:
    pd = None

try:
    BeautifulSoup = import_module("bs4").BeautifulSoup
except ImportError:
    BeautifulSoup = None

try:
    selenium = import_module("selenium")
    webdriver = selenium.webdriver
    Service = import_module("selenium.webdriver.chrome.service").Service
except (ImportError, AttributeError):
    webdriver = None
    Service = None

URL = "https://books.toscrape.com/"
BASLIK_SECICI = "article.product_pod h3 a" 
SONRAKI_SECICI = "li.next a"                 
SAYFA_SAYISI = 5                            

def tarayici_ac():
    surucu = Path(__file__).with_name("chromedriver.exe")
    if surucu.exists():
        return webdriver.Chrome(service=Service(str(surucu)))
    return webdriver.Chrome()

def basliklari_cek(corba):
    return [a.get("title") or a.get_text(strip=True) for a in corba.select(BASLIK_SECICI)]

def tara(driver):
    kayitlar = []
    sayfa = 1
    driver.get(URL)

    while sayfa <= SAYFA_SAYISI:
        corba = BeautifulSoup(driver.page_source, "html.parser")

        basliklar = basliklari_cek(corba)
        print(f"\n--- Sayfa {sayfa} ({len(basliklar)} başlık) ---")
        for baslik in basliklar:
            print(baslik)
            kayitlar.append({"Sayfa": sayfa, "Başlık": baslik})

        sonraki = corba.select_one(SONRAKI_SECICI)
        if sonraki is None or sayfa == SAYFA_SAYISI:
            break

        link = urljoin(driver.current_url, sonraki["href"])
        print("Sonraki sayfa linki:", link)
        driver.get(link)
        sayfa += 1

    return kayitlar

def main():
    for paket in ("selenium", "beautifulsoup4", "pandas", "openpyxl"):
        print(f"{paket}: {version(paket)}")

    driver = tarayici_ac()
    driver.implicitly_wait(10)
    try:
        kayitlar = tara(driver)
    finally:
        driver.quit()

    if not kayitlar:
        print("Başlık bulunamadı; seçicileri kontrol et.")
        return

    tablo = pd.DataFrame(kayitlar)
    tablo.to_excel("basliklar.xlsx", index=False)
    print(f"\n{len(tablo)} başlık basliklar.xlsx dosyasına yazıldı.")

if __name__ == "__main__":
    main()