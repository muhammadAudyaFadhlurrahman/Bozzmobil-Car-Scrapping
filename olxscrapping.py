from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import pandas as pd

# ========================================
#   SETUP CHROME (lebih stabil)
# ========================================
options = Options()
options.add_argument("--disable-blink-features=AutomationControlled")
options.add_argument("--disable-gpu")
options.add_argument("--disable-webgl")
options.add_argument("--disable-software-rasterizer")
options.add_argument("--start-maximized")
# options.add_argument("--headless=new")

driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 10)

url = "https://www.olx.co.id/jakarta-selatan_g4000030/mobil-bekas_c198/q-ayla-r-2021"
driver.get(url)
time.sleep(3)

# ========================================
#   LOAD SEMUA IKLAN
# ========================================
prev_count = -1
scroll_count = 0
max_scroll = 100

while scroll_count < max_scroll:
    scroll_count += 1
    driver.execute_script("window.scrollBy(0, 1500);")
    time.sleep(1)

    # klik "Muat lainnya" kalau ada
    try:
        btn = driver.find_element(By.CSS_SELECTOR, 'button[data-aut-id="btnLoadMore"]')
        driver.execute_script("arguments[0].click();", btn)
        print("Klik muat lainnya")
        time.sleep(1.5)
    except:
        pass

    items = driver.find_elements(By.CSS_SELECTOR, 'li[data-aut-id^="itemBox"]')
    curr_count = len(items)
    print("Iklan saat ini:", curr_count)

    if curr_count == prev_count:
        print("Semua iklan sudah muncul.")
        break

    prev_count = curr_count

# ========================================
#   SUB-FUNCTION: ambil deskripsi
# ========================================
def get_description(driver):
    try:
        desc = driver.find_element(By.CSS_SELECTOR, 'div._2CNvW')
        lines = desc.find_elements(By.TAG_NAME, "div")
        return "\n".join([x.text for x in lines if x.text.strip() != ""])
    except:
        return ""

# ========================================
#   AMBIL DATA IKLAN (halaman detail 1 TAB saja)
# ========================================
data = []
main_tab = driver.current_window_handle

for idx, item in enumerate(items):
    print(f"Proses {idx+1}/{len(items)}")

    # ---- ambil data dasar dari list ----
    try:
        title = item.find_element(By.CSS_SELECTOR, '[data-aut-id="itemTitle"]').text
    except:
        title = ""

    try:
        price = item.find_element(By.CSS_SELECTOR, '[data-aut-id="itemPrice"]').text
    except:
        price = ""

    try:
        location = item.find_element(By.CSS_SELECTOR, '[data-aut-id="itemDetails"]').text
    except:
        location = ""

    try:
        link = item.find_element(By.TAG_NAME, "a").get_attribute("href")
    except:
        link = ""

    try:
        km = item.find_element(By.CSS_SELECTOR, '[data-aut-id="itemAttribute_mileage"]').text
    except:
        km = ""

    try:
        transmission = item.find_element(By.CSS_SELECTOR, '[data-aut-id="itemAttribute_transmission"]').text
    except:
        transmission = ""


    # ---- buka halaman detail TANPA membuat tab baru ----
    driver.execute_script("window.open(arguments[0], '_blank');", link)
    driver.switch_to.window(driver.window_handles[1])
    time.sleep(1)

    description = get_description(driver)

    if km == "":
        try:
            km = driver.find_element(By.CSS_SELECTOR, 'div[data-aut-id="itemAttribute_mileage"]').text
        except:
            km = ""

    if transmission == "":
        try:
            transmission = driver.find_element(By.CSS_SELECTOR,'h2[data-aut-id="itemAttribute_transmission"]').text
        except:
            transmission =""

    # tutup tab detail
    driver.close()
    driver.switch_to.window(main_tab)

    # simpan
    data.append({
        "Judul": title,
        "Harga": price,
        "Lokasi": location,
        "KM": km,
        "Transmisi": transmission,
        "Deskripsi": description,
        "Link": link,
    })

# ========================================
#   SIMPAN EXCEL
# ========================================
df = pd.DataFrame(data)
df.to_excel("olx_Ayla_R_2021_full.xlsx", index=False)

driver.quit()
print("Scraping selesai. Total:", len(data))
