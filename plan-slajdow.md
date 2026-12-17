# Plan prezentacji v2 (assertion-evidence, EN, ~11 min, przed wynikami)

Zasada: nagłówek = zdanie-teza; pod nim jeden dowód wizualny. Pełne teksty i notatki
prelegenta: `build-deck.js` (jedna sekcja na slajd). Uwagi autora: `prompt.txt`.

| # | Slajd | Dowód | Czas |
|---|---|---|---|
| 1 | Tytuł: What happens when language models learn from language models? | 3 zwężające się histogramy | 0:20 |
| 2 | Pętla: następne modele uczą się z internetu pisanego przez modele | pętla 4 węzłów | 0:40 |
| 3 | Kreatywność = łączenie zwykłych elementów w nowe kombinacje; model na własnym tekście dryfuje ku tej samej | dwa wiersze: te same wejścia → różne wyjścia vs to samo wyjście | 0:50 |
| 4 | Model na własnym tekście traci właśnie rzadkie kombinacje | histogramy gen 0/2/5 z opisanymi osiami | 1:00 |
| 5 | W zasadzie różnorodność mogłaby przetrwać; dotychczasowe badania widzą jej spadek. Motywacja jako pytanie | rozwidlenie + pasek „Why I started” | 0:50 |
| 6 | LoRA: zamrożony model + mała ścieżka B·A przy każdej z 7 macierzy | blok q k v o / gate up down, 0,76% | 0:50 |
| 7 | Luka: wiemy / nie wiemy | dwie kolumny | 0:40 |
| 8 | Zmienia się jedna rzecz naraz | pipeline + „dlaczego stałe N” | 0:40 |
| 9 | Krok 1: dawka przy stałym rozmiarze | 6 pasków 0–100% | 0:40 |
| 10 | Krok 2: pokolenia | łańcuch Gen 0–5 + histogramy | 0:40 |
| 11 | Krok 3: replace vs accumulate | dwa wiersze bloków | 0:40 |
| 12 | Trzy miary | 3 wiersze | 0:40 |
| 13 | Hipoteza: różnorodność spada przed wynikiem w zadaniu | szkic wykresu | 0:50 |
| 14 | Mitygacja: liczy się odzyskanie połowy straty | paski przed/po | 0:40 |
| 15 | Infrastruktura (diploma-thesis/): config YAML → make_configs.py / main.py; zbiory danych i metryki jako wtyczki w rejestrach (DATASETS, EVALUATIONS) | config + skrypty + 2 rejestry | 0:50 |
| 16 | Setup gotowy: start zaraz po przydziale GPU w labie | oś czasu + core / jeśli zasoby pozwolą | 0:40 |
| 17 | Otwarte pytanie: czy AI utrzyma krzywą, czy dane z AI staną się wąskim gardłem | rozwidlona krzywa | 0:30 |

Suma ≈ 11:50. Ranki 4/64 i dodatkowe mitygacje są oznaczone „if resources allow”.
Fakt na slajdzie 6: 24,3 mln z 3,21 mld = 0,76% (z config.json Llama-3.2-3B-Instruct, r=16, 7 projekcji).
