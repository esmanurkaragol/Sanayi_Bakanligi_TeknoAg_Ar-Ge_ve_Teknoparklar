import requests
import pandas as pd

url = "https://teknoag.sanayi.gov.tr/api/biltek/agtmbilgileri?firmaAdi=&bilgi=false"

response = requests.get(url)
data = response.json()

df = pd.DataFrame(data)

df = df[['id', 'isim', 'sehirAdi', 'merkezTuru', 'sektorAdi']]

df.to_excel("teknoag_agtm_ıd_parse_02022026.xlsx", index=False, engine='openpyxl')

