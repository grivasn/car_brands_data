from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import pandas as pd
import time
import os

HEADLESS = False 
options = webdriver.ChromeOptions()
if HEADLESS:
    options.add_argument("--headless=new")
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")
options.add_argument("--disable-gpu")

driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
wait = WebDriverWait(driver, 10)

try:
    driver.get("https://www.arabalar.com.tr/araba-fiyatlari")
    time.sleep(2)

    grid_items = driver.find_elements(By.CSS_SELECTOR, ".grid_category-col")
    link_list = []
    
    for gi in grid_items:
        try:
            href = gi.find_element(By.CSS_SELECTOR, "a").get_attribute("href")
            marka = gi.find_element(By.CSS_SELECTOR, ".name").text.strip()
            link_list.append({"marka": marka, "href": href})
        except:
            continue

    veriler = []
    total_markalar = len(link_list)
    
    for idx, item in enumerate(link_list):
        marka = item["marka"]
        href = item["href"]

        print(f"\n🔹 [{idx+1}/{total_markalar}] Marka: {marka} - Modeller aranıyor...")
        
        driver.get(href)
        time.sleep(1)
        
        model_blocks = driver.find_elements(By.CSS_SELECTOR, ".bas-fiyat-yuks")
        
        if not model_blocks:
            print(f"⚠️ {marka} için hiç model bulunamadı")
            continue
        
        total_modeller = len(model_blocks)
        print(f"🔸 {total_modeller} model bulundu")
        
        for model_idx, block in enumerate(model_blocks):
            try:
                model = block.find_element(By.CSS_SELECTOR, "h2").text.strip()
                
                try:
                    model_link = block.find_element(By.CSS_SELECTOR, "a").get_attribute("href")
                except:
                    model_link = href
                
                print(f"   [{model_idx+1}/{total_modeller}] Model: {model}")
                
                driver.get(model_link)
                time.sleep(1)

                try:
                    table_rows = driver.find_elements(By.CSS_SELECTOR, ".fiyat-listesi tbody tr")
                except:
                    table_rows = []

                if not table_rows:
                    print(f"      ⚠️ Versiyon bilgisi bulunamadı")
                    continue

                for tr in table_rows:
                    try:
                        versiyon_adi = tr.find_element(By.CSS_SELECTOR, "td.versiyon-adi").text.strip()
                    except:
                        versiyon_adi = "N/A"
                    
                    try:
                        versiyon_fiyat = tr.find_element(By.CSS_SELECTOR, "td.versiyon-fiyati").text.strip()
                        versiyon_fiyat = versiyon_fiyat.replace(" TL", "").replace(".", "").strip()
                        if not versiyon_fiyat:
                            versiyon_fiyat = "0"
                    except:
                        versiyon_fiyat = "0"

                    veriler.append({
                        "Marka": marka,
                        "Model": model,
                        "Versiyon": versiyon_adi,
                        "Versiyon Fiyatı": versiyon_fiyat
                    })

                    print(f"      ➜ Versiyon: {versiyon_adi} | Fiyat: {versiyon_fiyat}")
                driver.back()
                time.sleep(0.5)

            except Exception as e:
                print(f"⚠️ Model çekilirken hata: {str(e)}")
            
            time.sleep(0.3)

    df = pd.DataFrame(veriler)
    out_fname = "arabalar_marka_model_versiyon.xlsx"
    df.to_excel(out_fname, index=False)
    
    print("\n✅ İşlem tamamlandı!")
    print(f"🔹 Toplam marka sayısı: {total_markalar}")
    print(f"🔹 Toplam çekilen satır sayısı: {len(df)}")
    print(f"🔹 Excel kaydedildi: {os.path.abspath(out_fname)}")

finally:
    driver.quit()
