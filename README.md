# Analiza KPI meczu piłkarskiego – dashboard w Streamlit

Interaktywny dashboard dla sztabu szkoleniowego na podstawie danych z analizy nagrania meczu
**Polska – Szwecja 1:1** (Liga Narodów UEFA, 17.11.2026).

## Uruchomienie

```bash
pip install -r requirements.txt
python -m streamlit run app.py
```

## Zawartość

| Zakładka | Punkt zadania |
|---|---|
| 📥 Dane i model | 1. Import i przygotowanie danych (schemat gwiazdy, kontrola jakości) |
| 📊 KPI | 2. Obliczenie KPI (z odpowiednikami miar DAX) |
| 🎯 Cele | 3. Porównanie z wartościami docelowymi (edytowalne) |
| ⏱️ Dynamika w okienkach | 4. Dynamika wskaźników w okienkach czasowych meczu |
| 🧭 Strefy i zdarzenia | 5. Interaktywny dashboard – strefy boiska, eksplorator zdarzeń |
| 📝 Wnioski i rekomendacje | 6. Wnioski i rekomendacje + eksport raportu |

Dane: `zdarzenia z meczu.xlsx` (tabela faktów `Zdarzenia_meczu`, wymiary `Okienka_czasowe`, `Typy_zdarzen`,
`Strefy`, tabela referencyjna `Cele_KPI`).
