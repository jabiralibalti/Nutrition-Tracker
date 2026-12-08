# Pakistani Food Calorie & Nutrition Tracker

A beginner-friendly local Streamlit app for logging common Pakistani foods and approximate nutrition values.

## Files
- `app.py` — Streamlit application
- `requirements.txt` — Python dependencies
- `nutrition_tracker.xlsx` — created automatically the first time the app runs

## Setup (Windows)
1. Install Python 3.10 or newer.
2. Open Command Prompt in this project folder.
3. Create a virtual environment (recommended):
   ```bash
   py -m venv .venv
   .venv\Scripts\activate
   ```
4. Install dependencies:
   ```bash
   py -m pip install -r requirements.txt
   ```
5. Run the app:
   ```bash
   streamlit run app.py
   ```
6. Streamlit will open the app in your browser. The Excel workbook is saved in the same folder.

## Notes
- Food nutrition values are approximate estimates per stated serving. Recipes and cooking oil can change values significantly.
- The app only provides estimated energy calculations for adults aged 18+ who are not pregnant.
- It does not generate automatic weight-loss or weight-gain calorie adjustments.
- Pregnancy and under-18 profiles do not receive personalized calorie targets.
- Keep a backup copy of `nutrition_tracker.xlsx` if the food log is important.
