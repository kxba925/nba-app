# NBA Prop Model – aplikacja na Androida

Lekka aplikacja (PWA), która **wyświetla wyniki Twojego modelu** na telefonie. Cały model nadal liczy się w Pythonie na komputerze; aplikacja czyta jeden plik `slate.json`.

```
komputer (1–2 razy dziennie)                         telefon
NBA_DAILY.py ─► puller ─► predyktor ─► app/slate.json ─► (hosting) ─► aplikacja
                              └────────► nba_evaluation.xlsx
```

## Co jest w aplikacji
- **Typy** – karty zawodników: linia z przyciskami −/+ (albo wpisz własną), projekcja modelu, prawdopodobieństwo over, werdykt i pasek zakresu (przedział 80% i 50%). Po zmianie linii prawdopodobieństwo przelicza się od razu tym samym wzorem co w predyktorze (rozkład ujemny dwumianowy). Filtry: statystyka, tylko z przewagą, tylko mocne, OVER/UNDER, wyszukiwarka, sortowanie. Dotknięcie nagłówka karty pokazuje mnożniki i szczegóły.
- **Mecze** – przewidywany wynik, suma, zwycięzca i prawdopodobieństwo. Wpisz spread (gospodarzy) i total z rynku, a aplikacja pokaże przewagę z ostrzeżeniem ⚠ przy dużej różnicy.
- **Wyniki** – trafione typy, jednostki przy −110, błąd projekcji, kalibracja i ostatnie typy (pojawiają się, gdy mecze trafią do bazy).
- **CSV** – interaktywny kreator zakładki z podpowiedziami zawodników z aktualnego slate'u i listą drużyn; wybór meczu uzupełnia przeciwnika, HOME/AWAY, spread drużyny zawodnika, total i datę. Wpisy można edytować, usuwać i eksportować do `nba_player_props.csv`.
- **Info** – wiek danych, ostrzeżenia modelu, adres pliku z danymi, reset linii.

Linie, które zmienisz, zapisują się tylko na tym telefonie i **kasują się same przy nowej dacie slate'u**.

## 1. Test na własnym komputerze
```
python NBA_DAILY.py --skip-pull
python -m http.server 8000 --directory app
```
Otwórz `http://localhost:8000`. Na telefonie w tej samej sieci Wi-Fi: `http://ADRES-IP-KOMPUTERA:8000` (strona działa, ale bez instalacji i trybu offline – te wymagają HTTPS).

## 2. Hosting (żeby telefon miał dane zawsze)
Najprościej **GitHub Pages** (za darmo):
1. Załóż repozytorium (np. `nba-app`) na GitHubie.
2. W folderze `app` wykonaj: `git init -b main`, `git remote add origin <adres repozytorium>`, `git add -A`, `git commit -m start`, `git push -u origin main`.
3. GitHub → Settings → Pages → Branch: `main`, folder `/ (root)`.
4. Adres: `https://TWOJ-LOGIN.github.io/nba-app/`.
5. Od teraz `python NBA_DAILY.py --push` sam wysyła świeży `slate.json`.

**Uwaga o prywatności:** na darmowym koncie repozytorium i strona są publiczne – każdy, kto zna link, zobaczy Twoje typy. Jeśli to ma być prywatne: Cloudflare Pages z Cloudflare Access, Netlify z hasłem albo własny serwer za VPN (np. Tailscale).

## 3. Instalacja na Androidzie
Chrome → otwórz adres → menu ⋮ → **Zainstaluj aplikację** (lub „Dodaj do ekranu głównego”). Działa jak zwykła aplikacja, a bez internetu pokazuje ostatnio pobrane dane.

## 4. Codzienny rytm (czas warszawski)
Proponuję dwa uruchomienia:
- **ok. 09:00** – mecze z poprzedniej nocy są już w bazie: ocena wczorajszych typów i nowy slate,
- **ok. 23:30** – po finalnych raportach kontuzji, przed pierwszym meczem (ok. 01:00).

Przed drugim uruchomieniem odśwież `nba-injury-report.csv`.

- **Windows:** Harmonogram zadań → Utwórz zadanie podstawowe → program `python`, argumenty `NBA_DAILY.py --push`, „Rozpocznij w” = folder ze skryptami.
- **Linux / macOS:** `0 9,23 * * * cd /sciezka && python3 NBA_DAILY.py --push >> daily.log 2>&1`

## Plik wejściowy `daily_bets.csv`
Kolumny eksportu CSV: `player,stat,line,opponent,location,spread,total,date` (stat: PTS, REB, AST, PRA, TO). Dodatkowe kolumny (np. `line_source`) są ignorowane. `date` w formacie `RRRR-MM-DD` (albo `dd.mm.rrrr`). Spread to spread **drużyny zawodnika** (minus = faworyt).

## Ograniczenia – warto wiedzieć
- **Dokładność modelu jest skromna.** Backtest daje kilka procent lepszy wynik niż średnia sezonowa na próbie kilkuset gier. Aplikacja ładnie pokazuje te same liczby; sama przewagi nie tworzy. Oceniaj na setkach typów (zakładka Wyniki).
- **Linie z pliku przykładowego to linie referencyjne**, nie bukmacherskie. Dopóki nie wpiszesz prawdziwych linii, „przewaga” znaczy tylko „model vs średnia sezonowa”.
- **Świeżość danych:** gdy baza meczów jest starsza niż slate, aplikacja pokazuje żółty baner. Najpierw uruchom puller.
- **Dane NBA** pochodzą z nieoficjalnego `nba_api` – do użytku osobistego. Zakłady u legalnych operatorów w Polsce są regulowane; publikacja aplikacji związanej z zakładami w Google Play podlega osobnym zasadom, więc zostań przy własnej instalacji.
- Przeglądarkowa aplikacja nie ma widżetów ani powiadomień push; to wymagałoby wersji natywnej.

## Pliki
`index.html`, `manifest.webmanifest`, `sw.js`, `icon-*.png` – aplikacja; `slate.json` – dane (nadpisywane przez `NBA_DAILY.py`).
