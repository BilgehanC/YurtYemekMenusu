import pandas as pd
import json
import re

# Dosya ismin ve sekme isimlerin (Bunların doğru olduğundan emin ol)
excel_dosyasi = "menu1125.xlsx"
sheet_aksam = "AKŞAM MENÜ"
sheet_kahvalti = "KAHVALTI"

final_json = {}

def clean_text(text):
    if pd.isna(text): return None
    text = str(text).strip().replace('\n', ' ')
    if text == "" or "KAL" == text or "MENÜ" == text or "SALATBAR" == text: return None
    return text

def fix_date(val):
    """Tarihi stringe çevirip saat kısmını atar."""
    val_str = str(val)
    # Eğer "2025-11-27 00:00:00" gelirse boşluktan bölüp ilk parçayı alır
    if " " in val_str:
        val_str = val_str.split(" ")[0]
    return val_str

# --- AKŞAM MENÜSÜ ---
try:
    df_aksam = pd.read_excel(excel_dosyasi, sheet_name=sheet_aksam, header=None)
    
    date_cols = []
    for r in range(len(df_aksam)):
        for c in range(len(df_aksam.columns)):
            val = fix_date(df_aksam.iat[r, c]) # fix_date fonksiyonunu kullandık
            if re.match(r'\d{4}-\d{2}-\d{2}', val):
                date_cols.append({'date': val, 'row': r, 'col': c})

    for item in date_cols:
        date_str = item['date']
        # JSON'da anahtarı oluştur (Eğer yoksa)
        if date_str not in final_json:
            final_json[date_str] = {"kahvalti": [], "aksam": {"ana_menu": [], "salatbar": []}}
            
        start_row = item['row'] + 2
        menu_col = item['col']
        salatbar_col = item['col'] + 2
        
        # Yemekler
        for i in range(start_row, len(df_aksam)):
            val = clean_text(df_aksam.iat[i, menu_col])
            if val == "TOPLAM" or (isinstance(val, str) and "TOPLAM" in val): break
            if val:
                final_json[date_str]["aksam"]["ana_menu"].append(val)
        
        # Salatbar
        for i in range(start_row, len(df_aksam)):
            val = clean_text(df_aksam.iat[i, salatbar_col])
            if val == "TOPLAM" or (isinstance(val, str) and "TOPLAM" in val): break
            if val:
                final_json[date_str]["aksam"]["salatbar"].append(val)
                
    print(f"✅ {sheet_aksam} sekmesi işlendi.")
except Exception as e:
    print(f"❌ Hata (Akşam): {e}")

# --- KAHVALTI MENÜSÜ ---
try:
    df_kahvalti = pd.read_excel(excel_dosyasi, sheet_name=sheet_kahvalti, header=None)
    
    date_cols_k = []
    for r in range(len(df_kahvalti)):
        for c in range(len(df_kahvalti.columns)):
            val = fix_date(df_kahvalti.iat[r, c]) # fix_date kullandık
            if re.match(r'\d{4}-\d{2}-\d{2}', val):
                date_cols_k.append({'date': val, 'row': r, 'col': c})

    for item in date_cols_k:
        date_str = item['date']
        if date_str not in final_json:
             final_json[date_str] = {"kahvalti": [], "aksam": {"ana_menu": [], "salatbar": []}}

        start_row = item['row'] + 1 
        menu_col = item['col']
        
        for i in range(start_row, len(df_kahvalti)):
            val = clean_text(df_kahvalti.iat[i, menu_col])
            if val == "TOPLAM" or (isinstance(val, str) and "TOPLAM" in val): break
            if val:
                final_json[date_str]["kahvalti"].append(val)
                
    print(f"✅ {sheet_kahvalti} sekmesi işlendi.")

except Exception as e:
    print(f"❌ Hata (Kahvaltı): {e}")

# Dosyayı kaydet
with open('menu.json', 'w', encoding='utf-8') as f:
    json.dump(final_json, f, ensure_ascii=False, indent=2)

print("\n🚀 menu.json YENİ FORMATLA GÜNCELLENDİ!")