import requests
import pandas as pd
import time

df_id = pd.read_excel("teknoag_agtm_ıd_parse_02022026.xlsx", engine="openpyxl")

ids = df_id["id"].tolist()

records = []

for company_id in ids:
    detay_url = f"https://teknoag.sanayi.gov.tr/api/biltek/AgtmBilgileriDetay?id={company_id}&bilgi=false"
    
    detay_response = requests.get(detay_url)
    
    if detay_response.status_code == 200:
        detay_data = detay_response.json()
        
        if isinstance(detay_data, list) and len(detay_data) > 0:
            detay_data = detay_data[0]  # İlk öğeyi al
        else:
            detay_data = {}  # Boş liste gelirse, boş sözlük kullan
        
        # Gerekli bilgileri al
        record = {
            "id": company_id,
            "url": detay_url,
            "adres": detay_data.get("adres", ""),
            "telefon": detay_data.get("telefon", ""),
            "eposta": detay_data.get("eposta", ""),
            "webSayfasi": detay_data.get("webSayfasi", ""),
            "facebookAdres": detay_data.get("facebookAdres", ""),
            "linkedInAdres": detay_data.get("linkedInAdres", ""),
            "twitterAdres": detay_data.get("twitterAdres", ""),
            "hakkinda": detay_data.get("hakkinda", ""),
            "yetkili": detay_data.get("yetkili", ""),
            "yetkiliEposta": detay_data.get("yetkiliEposta", ""),
            "yetkiliTelefon": detay_data.get("yetkiliTelefon", ""),
            "isletmeBilgisi": detay_data.get("isletmeBilgisi", ""),
            "toplamPersonelSayisi": detay_data.get("toplamPersonelSayisi", "")
        }
        
        records.append(record)

        print(f"ID: {company_id} verisi başarıyla çekildi ve eklendi.")

    else:
        print(f"ID: {company_id} için veri çekme başarısız! HTTP Kod: {detay_response.status_code}")

    time.sleep(1)

# DataFrame oluştur
df = pd.DataFrame(records)
df.to_excel("teknog_agtm_DETAY_02022026.xlsx", index=False, engine="openpyxl")


