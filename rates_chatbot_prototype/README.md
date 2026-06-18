# Rates Assistant - Streamlit Prototype

Deploy on Streamlit Community Cloud with main file path:

`rates_chatbot_prototype/app.py`

Included fixes in this build:
- Pre-loaded workbook (`Test.xlsm`).
- Button choices for clarifications.
- Pending choices no longer repeat after selection.
- New request vs modification handling.
- Typo-tolerant matching for offices, rate cards, names, ranks and currencies.
- Banded cards use only populated banded-rank rows.
- Detailed cards do not show PQE.
- PQE lookup questions return a direct answer.
- Single-rate lookup intent: e.g. “what is a partner rate in London?” returns a single-rate workflow rather than a full rate card.
- All-office exports use a matrix layout closer to the source workbook.
