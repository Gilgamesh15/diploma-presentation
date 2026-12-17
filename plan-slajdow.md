# Plan prezentacji (assertion-evidence, ~11 min, przed wynikami)

Zasada: nagłówek = pełne zdanie-teza (max 2 linijki); pod nim jeden dowód wizualny, nie
punkty. Czytając same nagłówki, słuchacz zna całą historię. Notatki = co mówię (2–4 zdania).
Źródło faktów: `docs/experimental-design.md` (sekcje w nawiasach).

---

## 1. Tytuł (0:20)
**Dowód:** tytuł pracy, autor, promotor. Nic więcej.

## 2. Haczyk (0:45)
**Nagłówek:** Kolejne modele językowe będą się uczyć z internetu, który w coraz większej
części napisały poprzednie modele.
**Dowód:** pętla: ludzie piszą → model się uczy → model pisze → tekst trafia do sieci → następny model.
**Mówię:** to już się dzieje; pytanie nie brzmi „czy”, tylko „co się wtedy psuje i jak szybko”.

## 3. Model collapse (1:00)
**Nagłówek:** Model trenowany na własnych tekstach z każdym pokoleniem traci rzadkie przypadki.
**Dowód:** 3 histogramy obok siebie (pokolenie 0, 2, 5): rozkład się zwęża, ogony znikają.
**Mówię:** Shumailov i in. (Nature 2024). Najpierw giną rzadkie słowa i nietypowe odpowiedzi,
dopiero potem widać spadek jakości. Ten rysunek wróci na slajdzie 9.

## 4. LoRA (1:15)
**Nagłówek:** LoRA nie zmienia modelu, tylko dokłada do niego małą poprawkę o niskim rzędzie.
**Dowód:** diagram W (zamrożone, duże) + B·A (wąskie, trenowane); pod spodem jedna liczba:
ułamek trenowanych parametrów: 0,76% (24,3 mln z 3,21 mld; z config.json Llama-3.2-3B-Instruct, r=16, 7 projekcji).
**Mówię:** tak dziś najczęściej dostraja się modele, bo jest tanio; to tę ścieżkę
będą zalewać dane syntetyczne.

## 5. Luka (1:00)
**Nagłówek:** Wiadomo już, że LoRA nie chroni przed kolapsem — nie wiadomo, od jakiej dawki
i czy wielkość adaptera ma znaczenie.
**Dowód:** dwie kolumny: „Wiemy” (kolaps przy QLoRA r=16: Mitchell 2026, Kovač 2025) /
„Nie wiemy” (dawka przy stałym rozmiarze danych; rank adaptera; kod z testami; mitygacje
w jednym protokole). (§0)
**Mówię:** nie twierdzę, że odkrywam kolaps; wkład to jeden kontrolowany protokół.

## 6. Pytania (0:45)
**Nagłówek:** Badam cztery rzeczy: ile danych syntetycznych szkodzi, jak szybko rośnie
szkoda w pokoleniach, czy większy adapter psuje się bardziej i co to hamuje.
**Dowód:** 4 kafelki z ikoną/pojedynczym słowem: Dawka · Pokolenia · Pojemność · Mitygacja.
**Mówię:** każdy kafelek = jeden etap eksperymentu, wracają na slajdach 8 i 10.

## 7. Co trzymam stałe (1:00)
**Nagłówek:** Zmieniam jedną rzecz naraz — wszystko inne jest identyczne w każdym przebiegu.
**Dowód:** schemat pipeline'u: dane ludzkie (oasst1 / kod Python) → mieszanka f% syntetycznych
(N = 10 000, stały rozmiar) → QLoRA na Llama 3.2 3B → ewaluacja. Zmieniany czynnik na kolor. (§1, §2)
**Mówię:** stały rozmiar zbioru to klucz — inaczej nie wiadomo, czy szkodzi syntetyk,
czy mniejsza ilość danych.

## 8. Siatka eksperymentu (1:15)
**Nagłówek:** Każda kratka to osobny adapter — 3 ziarna, ten sam test, razem ok. 120–150 adapterów.
**Dowód:** macierz: wiersze = f ∈ {0, 10, 25, 50, 75, 100}%, kolumny = zadanie (ogólne / kod);
obok mniejsze paski: 5 pokoleń (replace vs accumulate), rank {4, 16, 64}, mitygacje. (§4)
**Mówię:** minimum, które odpowiada na pytania, to 40 adapterów; reszta, jeśli starczy GPU.

## 9. Jak mierzę „psucie się” (0:45)
**Nagłówek:** Kolaps mierzę trzema miarami: zaskoczenie tekstem ludzkim, różnorodność
odpowiedzi i wynik w zadaniu.
**Dowód:** 3 ikony/kolumny: perplexity na tekście ludzkim · distinct-2 / entropia · IFEval /
HumanEval+. Każda porównana z adapterem 0%. (§3)
**Mówię:** różnorodność to ten zwężający się rozkład ze slajdu 3.

## 10. Hipotezy (1:15)
**Nagłówek:** Spodziewam się, że różnorodność spadnie wcześniej niż wynik w zadaniu —
benchmark zauważy problem ostatni.
**Dowód:** szkic wykresu (wyraźnie podpisany „hipoteza”): oś X = % syntetycznych,
dwie krzywe — różnorodność spada wcześnie, wynik zadania później; zaznaczone „kolano” ~20–30%. (§5: H2b, H7)
**Mówię:** pozostałe hipotezy jednym zdaniem: większy rank psuje się bardziej (H8),
akumulowanie danych spowalnia kolaps (H3). Hipotezy i reguły decyzji zapisane przed wynikami.

## 11. Mitygacja (0:45)
**Nagłówek:** Sprawdzę, czy prosty filtr i domieszka danych ludzkich odzyskują połowę strat.
**Dowód:** przed/po: pasek „0% → 100%” (strata) i obok miejsce na „z filtrem” / „z 20% danych ludzkich”. (§4 Wave 4)
**Mówię:** filtr perplexity nie wymaga zewnętrznego modelu, czyli kosztuje zero.

## 12. Ograniczenia i plan (0:45)
**Nagłówek:** To jeden model 3B i dwa zadania — wynik mówi o mechanizmie, nie o wszystkich LLM.
**Dowód:** po lewej 3 ograniczenia, po prawej oś czasu: pilot → dawka → pokolenia → mitygacje.
**Mówię:** stan prac [UZUPEŁNIĆ: co działa, gdzie liczę — lab AGH / Colab L4].

## 13. Zakończenie (0:30)
**Nagłówek:** Jeśli dane syntetyczne trafią do dostrajania, chcę wiedzieć, ile ich można
dodać — i co mierzyć, żeby zauważyć problem na czas.
**Dowód:** wraca pętla ze slajdu 2.
**Mówię:** zakończyć tym zdaniem, nie „dziękuję”.

---
Suma: ~11:20. Do skrócenia w razie potrzeby: 6 łączy się z 5, 9 z 7.
