from PyInstaller.utils.hooks import collect_all

datas = []
hiddenimports = []

# Añadir pandas y dependencias
pandas_datas, pandas_hidden = collect_all('pandas')
datas += pandas_datas
hiddenimports += pandas_hidden

# Añadir openpyxl
openpyxl_datas, openpyxl_hidden = collect_all('openpyxl')
datas += openpyxl_datas
hiddenimports += openpyxl_hidden

# Añadir fuzzywuzzy
fuzzywuzzy_datas, fuzzywuzzy_hidden = collect_all('fuzzywuzzy')
datas += fuzzywuzzy_datas
hiddenimports += fuzzywuzzy_hidden