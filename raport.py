import csv
from pathlib import Path

from openpyxl import Workbook

# folder, w którym leży ten skrypt, a w nim folder Dane
folder_projektu = Path(__file__).parent
folder_danych = folder_projektu / "Dane"

# tu zbierzemy wiersze ze wszystkich plików
raport = []

for plik in folder_danych.glob("*.csv"):
    with open(plik, encoding="utf-8-sig", newline="") as f:
        for wiersz in csv.DictReader(f):
            raport.append(wiersz)
    print(f"Wczytano: {plik.name}")

# sortujemy po dacie
raport.sort(key=lambda wiersz: wiersz["data"])

# tworzymy nowy plik Excel z pierwszym arkuszem
skoroszyt = Workbook()
arkusz = skoroszyt.active
arkusz.title = "Sprzedaż"

# nagłówki
arkusz.append(["Data", "Produkt", "Ilość", "Cena", "Wartość"])

suma = 0
sumy_produktow = {}  # słownik: nazwa produktu -> wartość sprzedaży

for wiersz in raport:
    # z CSV wszystko przychodzi jako tekst, więc zamieniamy na liczby
    ilosc = int(wiersz["ilosc"])
    cena = float(wiersz["cena"])
    wartosc = ilosc * cena
    suma += wartosc
    arkusz.append([wiersz["data"], wiersz["produkt"], ilosc, cena, wartosc])

    # dodajemy wartość do sumy danego produktu
    produkt = wiersz["produkt"]
    sumy_produktow[produkt] = sumy_produktow.get(produkt, 0) + wartosc

# wiersz z sumą na końcu
arkusz.append(["", "", "", "RAZEM", suma])

# szerokość kolumn i format kwot
for kolumna in "ABCDE":
    arkusz.column_dimensions[kolumna].width = 15

for numer in range(2, arkusz.max_row + 1):
    arkusz[f"D{numer}"].number_format = "0.00"
    arkusz[f"E{numer}"].number_format = "0.00"

# drugi arkusz: sumy dla produktów
arkusz_produkty = skoroszyt.create_sheet("Produkty")
arkusz_produkty.append(["Produkt", "Wartość sprzedaży"])

# od największej sprzedaży do najmniejszej
posortowane = sorted(sumy_produktow.items(), key=lambda para: para[1], reverse=True)

for produkt, wartosc in posortowane:
    arkusz_produkty.append([produkt, wartosc])

arkusz_produkty.column_dimensions["A"].width = 20
arkusz_produkty.column_dimensions["B"].width = 22

for numer in range(2, arkusz_produkty.max_row + 1):
    arkusz_produkty[f"B{numer}"].number_format = "0.00"

plik_wynikowy = folder_projektu / "raport_sprzedazy.xlsx"
skoroszyt.save(plik_wynikowy)

print(f"Liczba wierszy: {len(raport)}")
print(f"Łączna sprzedaż: {suma:.2f} zł")
print(f"Zapisano: {plik_wynikowy.name}")