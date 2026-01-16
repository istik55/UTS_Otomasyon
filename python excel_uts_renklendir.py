# excel_uts_renklendir_v2.py
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time

# ---------- 1. Excel’i oku ----------
file_name = r" Kendi Dosya Yolun"   # << kendi yolun
df = pd.read_excel(file_name, dtype=str)
print("Sütunlar:", df.columns.tolist())                   # debug
urun_kodlari = df["excel sütün ismi (örn:Product Code"].dropna().tolist()

# ---------- 2. Selenium ----------
driver = webdriver.Chrome()
driver.maximize_window()
driver.get("https://utsuygulama.saglik.gov.tr/UTS/")
input("⏳ e-Devlet ile giriş yapıp ENTER'a bas...")

sonuclar = []   # her ürün için: "yesil" | "turuncu" | "kirmizi"

for kod in urun_kodlari:
    print(f"\n🔍 {kod}")
    try:
        # input görünür olana kadar bekle (15 sn)
        wait = WebDriverWait(driver, 15)
        katalog_input = wait.until(EC.visibility_of_element_located((By.ID, "katalogNoIn")))

        # JS ile scroll + focus
        driver.execute_script("arguments[0].scrollIntoView(true);", katalog_input)
        driver.execute_script("arguments[0].focus();", katalog_input)

        katalog_input.clear()
        katalog_input.send_keys(kod)

        # sorgula
        driver.find_element(By.XPATH, "//button[contains(text(),'Sorgula')]").click()
        time.sleep(3)   # sonuç gelene kadar

        page = driver.page_source

        if "Uygun Kayıt Bulunamadı" in page:
            sonuclar.append("kirmizi")
            print("🔴 Bulunamadı")
            continue

        # “Kayıt Durumu” sütun indeksini bul
        th_list = driver.find_elements(By.XPATH, "//th")
        durum_idx = None
        for i, th in enumerate(th_list, 1):
            if "Kayıt Durumu" in th.text:
                durum_idx = i
                break
        if durum_idx is None:
            sonuclar.append("kirmizi")
            print("🔴 Sütun yok → kırmızı")
            continue

        # ilk satırdaki durum hücresi
        td_xpath = f"(//tbody/tr/td[{durum_idx}])[1]"
        try:
            durum_text = driver.find_element(By.XPATH, td_xpath).text.strip()
        except:
            durum_text = ""

        if durum_text == "Kayıtlı":
            sonuclar.append("yesil")
            print("🟢 Kayıtlı")
        elif "Tekil" in durum_text:
            sonuclar.append("turuncu")
            print("🟠 Tekil durum var")
        else:
            sonuclar.append("kirmizi")
            print("🔴 Boş / bilinmeyen → kırmızı")

    except Exception as e:
        # herhangi bir selenium hatası → kırmızı ata, döngüye devam et
        print("❗ Hata:", e)
        sonuclar.append("kirmizi")

driver.quit()

# ---------- 3. Excel’i renklendir ----------
wb = load_workbook(file_name)
ws = wb.active

fill_map = {
    "yesil": PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid"),
    "turuncu": PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid"),
    "kirmizi": PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid"),
}

for row_idx, renk in enumerate(sonuclar, start=2):
    for col in range(1, ws.max_column + 1):
        ws.cell(row=row_idx, column=col).fill = fill_map[renk]

save_name = file_name.replace(".xlsx", "_RENKLI.xlsx")
wb.save(save_name)
print(f"\n✅ Renklendirme tamam: {save_name}")