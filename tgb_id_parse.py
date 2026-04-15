import requests
import pandas as pd
import urllib3

# SSL uyarılarını kapat (geçici çözüm – sertifika problemi için)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

url = "https://teknoag.sanayi.gov.tr/api/biltek/tgbfirmabilgileri?&bilgi=false"

try:
    # API çağrısı
    response = requests.get(url, verify=False, timeout=60)
    response.raise_for_status()

    # JSON al
    payload = response.json()

    # JSON dict mi list mi kontrol et
    if isinstance(payload, dict) and "data" in payload:
        rows = payload["data"]
    else:
        rows = payload

    # DataFrame oluştur
    df = pd.json_normalize(rows)

    # İstenen kolonlar
    columns = [
        "id",
        "isim",
        "sehirAdi",
        "kuluckaFirmasi",
        "tgbAdi",
        "isModeli",
        "toplamPersonelSayisi"
    ]

    # Kolonlar yoksa bile hata vermesin
    df = df.reindex(columns=columns)

    # Excel’e yaz
    output_file = "teknoag_teknopark_id_parse_010142026.xlsx"
    df.to_excel(output_file, index=False, engine="openpyxl")

    print("✔ İşlem başarılı")
    print(f"✔ Dosya oluşturuldu: {output_file}")
    print(f"✔ Kayıt sayısı: {len(df)}")

except requests.exceptions.RequestException as e:
    print("❌ HTTP / SSL Hatası:")
    print(e)

except ValueError as e:
    print("❌ JSON parse hatası:")
    print(e)

except Exception as e:
    print("❌ Beklenmeyen hata:")
    print(e)
