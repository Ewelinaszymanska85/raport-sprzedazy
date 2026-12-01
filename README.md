# Raport sprzedaży

Skrypt w Pythonie, który automatycznie tworzy raport sprzedaży z kilku plików CSV.

## Co robi program

- wczytuje wszystkie pliki CSV z folderu `Dane`,
- łączy dane i sortuje je po dacie,
- liczy wartość każdej sprzedaży i łączną sumę,
- liczy sumę sprzedaży dla każdego produktu,
- zapisuje raport z dwoma arkuszami do pliku `raport_sprzedazy.xlsx`.

## Technologie

- Python
- moduły `csv` i `pathlib`
- biblioteka `openpyxl`

## Uruchomienie (Windows, PowerShell)

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
python -m pip install openpyxl
python raport.py
```

## Format danych

Każdy plik CSV (kodowanie UTF-8) musi mieć takie kolumny:

```text
data,produkt,ilosc,cena
2026-01-05,Kubek,3,25.00
```

Datę zapisujemy jako RRRR-MM-DD, a w cenie używamy kropki.

Dane w projekcie są wymyślone i służą do testów.