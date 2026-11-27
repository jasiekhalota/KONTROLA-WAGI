# Dziennik wagi — PWA

Prosta aplikacja do zapisywania wagi z wykresem trendu (średnia z 7 dni).
Działa offline, można ją zainstalować na telefonie i komputerze.
**Wszystkie dane zostają lokalnie na urządzeniu** (localStorage), nic nie trafia na serwer.

## Funkcje
- Szybki wpis pomiaru (data, waga, notatka), edycja i usuwanie
- Podsumowanie: ostatni pomiar, średnia z 7 dni, zmiana, odległość od celu, BMI
- Wykres 30 dni / 90 dni / rok / wszystko
- **Eksport do Excela (.xlsx)**: arkusz „Pomiary” (data, dzień tygodnia, waga, zmiana, średnia 7 dni, BMI, notatka) i arkusz „Podsumowanie”
- **Udostępnij plik Excel**: na telefonie otwiera systemowe menu udostępniania (mail, WhatsApp, Messenger, Dysk Google…)
- Eksport CSV (średnik + przecinek dziesiętny, czyli format polskiego Excela)
- Kopia zapasowa .json i wczytywanie z pliku (.json lub .csv)
- Tryb offline (service worker), instalacja jako aplikacja, powiadomienie o nowej wersji
- Jasny i ciemny motyw (zgodnie z ustawieniami systemu)

## Publikacja na GitHub Pages
1. Załóż nowe repozytorium na GitHubie, np. `dziennik-wagi`.
2. Wgraj **zawartość** tego folderu do głównego katalogu repozytorium
   (`index.html`, `sw.js`, `xlsx.js`, `manifest.webmanifest`, `.nojekyll`, folder `icons/`).
   - przez przeglądarkę: *Add file → Upload files* i przeciągnij pliki, albo
   - z terminala:
     ```bash
     git init
     git add .
     git commit -m "Dziennik wagi PWA"
     git branch -M main
     git remote add origin https://github.com/TWOJ-LOGIN/dziennik-wagi.git
     git push -u origin main
     ```
3. W repozytorium: **Settings → Pages → Build and deployment → Source: Deploy from a branch**,
   gałąź `main`, folder `/ (root)` → **Save**.
4. Po ok. minucie aplikacja będzie dostępna pod adresem
   `https://TWOJ-LOGIN.github.io/dziennik-wagi/`.

Wszystkie ścieżki są względne, więc aplikacja działa także w podkatalogu GitHub Pages.

## Instalacja na telefonie
- **Android (Chrome):** otwórz adres → przycisk „Zainstaluj aplikację” albo menu ⋮ → *Zainstaluj aplikację*.
- **iPhone (Safari):** przycisk *Udostępnij* → *Do ekranu początkowego*.

## Aktualizacja aplikacji
Po zmianie plików podbij numer wersji w `sw.js` (`const VERSION = 'v1.0.1'`).
Użytkownicy zobaczą komunikat „Dostępna jest nowa wersja” z przyciskiem *Odśwież*.

## Ważne o danych
Dane są zapisane w pamięci przeglądarki na konkretnym urządzeniu.
Wyczyszczenie danych przeglądarki lub odinstalowanie aplikacji je usuwa —
dlatego regularnie rób **kopię zapasową (.json)** albo eksport do Excela.
Kopię można wczytać na innym urządzeniu przyciskiem *Wczytaj z pliku…*.

## Struktura
```
index.html            aplikacja (HTML + CSS + JS)
xlsx.js               generator plików Excel (bez zewnętrznych bibliotek)
sw.js                 service worker (offline, cache)
manifest.webmanifest  manifest PWA
icons/                ikony aplikacji
.nojekyll             wyłącza Jekylla na GitHub Pages
```
