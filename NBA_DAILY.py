"""
NBA_DAILY - jedna komenda dziennie, która odświeża dane i aplikację na telefonie.

Łańcuch:
  1. NBA_ALL_TEAMS_PULLER.py          pobiera nowe mecze (można pominąć: --skip-pull)
  2. NBA_INJURY_PREDICTION_patched.py prognozy + zapis app/slate.json (--export-json); przy okazji ocenia wczorajsze typy
  3. NBA_EVALUATION.py                skoroszyt nba_evaluation.xlsx (można pominąć: --no-workbook)
  4. (opcjonalnie, --push)            git add / commit / push folderu app/ (np. GitHub Pages)

Użycie:
    python NBA_DAILY.py
    python NBA_DAILY.py --skip-pull --no-workbook
    python NBA_DAILY.py --push
    python NBA_DAILY.py --date 2026-11-13 --allow-conflicts      # argumenty po nieznanych flagach idą do predyktora

Zaplanowane uruchamianie (zapis do pliku): python NBA_DAILY.py >> daily.log 2>&1
Pliki wejściowe (jak dotąd): daily_bets.csv (lub games.csv), nba-injury-report.csv, skoroszyty z danymi.
"""
import argparse
import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
PULLER = 'NBA_ALL_TEAMS_PULLER.py'
PREDICTOR = 'NBA_INJURY_PREDICTION_patched.py'
EVALUATION = 'NBA_EVALUATION.py'
APP_DIR = 'app'


def run(title, cmd, critical=True):
    print(f"\n=== {title} ===")
    print('> ' + ' '.join(cmd))
    t0 = time.time()
    try:
        r = subprocess.run(cmd, cwd=HERE)
        code = r.returncode
    except OSError as e:
        print(f"!! nie udało się uruchomić: {e}")
        code = 1
    print(f"--- {title}: {'OK' if code == 0 else 'BŁĄD (kod ' + str(code) + ')'} ({time.time() - t0:.0f} s)")
    if code != 0 and critical:
        print("!! Zatrzymuję łańcuch - popraw błąd i uruchom ponownie.")
        sys.exit(code)
    return code == 0


def git_push(msg):
    app = os.path.join(HERE, APP_DIR)
    if shutil.which('git') is None:
        print("!! git nie jest zainstalowany - pomijam publikację.")
        return False
    if not os.path.isdir(os.path.join(app, '.git')):
        print(f"!! {APP_DIR}/ nie jest repozytorium git (zob. README_APP.md, krok hostingu) - pomijam publikację.")
        return False
    steps = [['git', '-C', app, 'add', '-A'], ['git', '-C', app, 'commit', '-m', msg, '--quiet'], ['git', '-C', app, 'push', '--quiet']]
    for i, cmd in enumerate(steps):
        r = subprocess.run(cmd, cwd=HERE)
        if r.returncode != 0:
            if i == 1:                                           # 'nothing to commit' is not an error
                print("(brak zmian do opublikowania)")
                continue
            print(f"!! {' '.join(cmd[:4])} nie powiodło się (kod {r.returncode}).")
            return False
    print("Opublikowano.")
    return True


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--skip-pull', action='store_true', help='nie pobieraj nowych meczów')
    ap.add_argument('--no-workbook', action='store_true', help='nie buduj nba_evaluation.xlsx')
    ap.add_argument('--push', action='store_true', help='po wszystkim wyślij folder app/ przez git')
    a, extra = ap.parse_known_args()

    for need in [PREDICTOR] + ([] if a.skip_pull else [PULLER]):
        if not os.path.exists(os.path.join(HERE, need)):
            sys.exit(f"Brak pliku {need} obok NBA_DAILY.py.")
    os.makedirs(os.path.join(HERE, APP_DIR), exist_ok=True)
    if not os.path.exists(os.path.join(HERE, APP_DIR, 'index.html')):
        print(f"UWAGA: {APP_DIR}/index.html nie istnieje - skopiuj tu pliki aplikacji (index.html, manifest, sw.js, ikony).")

    if not a.skip_pull:
        run('1/4 Pobieranie nowych meczów', [PY, PULLER], critical=False)       # a failed download still lets the app update (with a stale-data banner)
    else:
        print("\n(1/4 pominięte: --skip-pull)")
    run('2/4 Prognozy i eksport dla aplikacji', [PY, PREDICTOR, '--export-json', os.path.join(APP_DIR, 'slate.json')] + extra)
    if not a.no_workbook and os.path.exists(os.path.join(HERE, EVALUATION)):
        run('3/4 Skoroszyt oceny (Excel)', [PY, EVALUATION, '--no-refresh'], critical=False)
    else:
        print("\n(3/4 pominięte)")
    if a.push:
        print("\n=== 4/4 Publikacja ===")
        git_push('slate ' + time.strftime('%Y-%m-%d %H:%M'))
    else:
        print("\n(4/4 pominięte: bez --push; pliki są w folderze app/)")
    print("\nGotowe. Aplikacja pokaże nowe dane po odświeżeniu (Info -> Odśwież dane).")


if __name__ == '__main__':
    main()
