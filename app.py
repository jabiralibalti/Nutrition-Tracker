import streamlit as st
import pandas as pd
from pathlib import Path
from datetime import date
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

APP_DIR = Path(__file__).parent
DATA_FILE = APP_DIR / "nutrition_tracker.xlsx"

ACTIVITY_FACTORS = {
    "Sedentary (little or no exercise)": 1.2,
    "Lightly Active (light exercise 1–3 days/week)": 1.375,
    "Moderately Active (moderate exercise 3–5 days/week)": 1.55,
    "Very Active (hard exercise 6–7 days/week)": 1.725,
    "Extra Active (very intense physical activity)": 1.9,
}

# Approximate values per listed serving. Actual nutrition varies by recipe,
# ingredients, oil/ghee, portion size, and preparation method.
FOODS = [
    ("Roti", "Bread & Grains", "1 medium (40 g)", 120, 3.5, 24, 1.2),
    ("Chapati", "Bread & Grains", "1 medium (40 g)", 120, 3.5, 24, 1.2),
    ("Plain paratha", "Bread & Grains", "1 medium (80 g)", 260, 5, 35, 12),
    ("Aloo paratha", "Bread & Grains", "1 medium (120 g)", 320, 6, 45, 16),
    ("Naan", "Bread & Grains", "1 medium (90 g)", 260, 8, 48, 4),
    ("Whole-wheat bread", "Bread & Grains", "1 slice (30 g)", 75, 3, 13, 1),
    ("Cooked white rice", "Bread & Grains", "1 cup (160 g)", 205, 4, 45, 0.4),
    ("Brown rice", "Bread & Grains", "1 cup cooked (195 g)", 215, 5, 45, 1.8),
    ("Vegetable pulao", "Bread & Grains", "1 cup (200 g)", 280, 5, 48, 7),
    ("Chicken biryani", "Rice Dishes", "1 plate (350 g)", 550, 28, 65, 20),
    ("Beef biryani", "Rice Dishes", "1 plate (350 g)", 600, 25, 68, 25),
    ("Chicken pulao", "Rice Dishes", "1 plate (300 g)", 470, 25, 62, 13),
    ("Daal chawal", "Rice Dishes", "1 plate (350 g)", 420, 16, 72, 7),
    ("Plain daal", "Curries & Lentils", "1 bowl (200 g)", 190, 12, 28, 4),
    ("Daal mash", "Curries & Lentils", "1 bowl (200 g)", 230, 14, 30, 7),
    ("Chana daal", "Curries & Lentils", "1 bowl (200 g)", 210, 12, 32, 4),
    ("Aloo gobi", "Vegetable Dishes", "1 bowl (200 g)", 170, 4, 24, 7),
    ("Bhindi masala", "Vegetable Dishes", "1 bowl (200 g)", 180, 4, 18, 10),
    ("Palak paneer", "Vegetable Dishes", "1 bowl (200 g)", 260, 12, 14, 17),
    ("Mixed vegetable curry", "Vegetable Dishes", "1 bowl (200 g)", 180, 5, 22, 8),
    ("Chicken curry", "Meat & Poultry", "1 serving (200 g)", 320, 28, 8, 18),
    ("Chicken karahi", "Meat & Poultry", "1 serving (200 g)", 350, 30, 7, 21),
    ("Chicken tikka", "Meat & Poultry", "1 piece (120 g)", 210, 32, 2, 8),
    ("Grilled chicken", "Meat & Poultry", "100 g", 165, 31, 0, 3.6),
    ("Beef curry", "Meat & Poultry", "1 serving (200 g)", 360, 25, 8, 24),
    ("Seekh kebab", "Meat & Poultry", "1 kebab (80 g)", 190, 14, 3, 13),
    ("Chapli kebab", "Meat & Poultry", "1 kebab (100 g)", 260, 17, 8, 18),
    ("Fish curry", "Fish & Seafood", "1 serving (200 g)", 260, 24, 8, 14),
    ("Fried fish", "Fish & Seafood", "1 piece (100 g)", 230, 20, 10, 12),
    ("Boiled egg", "Eggs & Dairy", "1 large", 78, 6.3, 0.6, 5.3),
    ("Omelette", "Eggs & Dairy", "1 egg omelette", 120, 7, 1, 9),
    ("Milk (whole)", "Eggs & Dairy", "1 cup (240 ml)", 150, 8, 12, 8),
    ("Plain yogurt", "Eggs & Dairy", "1 cup (245 g)", 150, 8.5, 11, 8),
    ("Lassi (sweet)", "Drinks", "1 glass (250 ml)", 220, 7, 32, 7),
    ("Chai with milk and sugar", "Drinks", "1 cup (200 ml)", 90, 3, 12, 3),
    ("Black tea, no sugar", "Drinks", "1 cup (200 ml)", 2, 0, 0, 0),
    ("Orange juice", "Drinks", "1 glass (250 ml)", 110, 2, 26, 0.3),
    ("Apple", "Fruit", "1 medium (180 g)", 95, 0.5, 25, 0.3),
    ("Banana", "Fruit", "1 medium (118 g)", 105, 1.3, 27, 0.4),
    ("Mango", "Fruit", "1 cup pieces (165 g)", 100, 1.4, 25, 0.6),
    ("Dates", "Fruit", "2 dates (16 g)", 45, 0.4, 12, 0),
    ("Roasted chana", "Snacks", "1 handful (30 g)", 120, 6, 18, 2),
    ("Samosa", "Snacks", "1 medium (100 g)", 260, 5, 30, 14),
    ("Pakora", "Snacks", "1 serving (100 g)", 280, 6, 28, 17),
    ("Biscuit", "Snacks", "2 biscuits (20 g)", 95, 1.5, 14, 3.5),
    ("Peanuts", "Snacks", "1 handful (30 g)", 170, 7, 5, 14),
    ("Kheer", "Desserts", "1 small bowl (150 g)", 220, 6, 38, 5),
    ("Gulab jamun", "Desserts", "1 piece (50 g)", 150, 2, 25, 5),
    ("Jalebi", "Desserts", "1 piece (40 g)", 150, 1, 30, 4),
    ("Fruit chaat", "Snacks", "1 bowl (200 g)", 130, 2, 32, 0.5),
]

MEALS = ["Breakfast", "Lunch", "Dinner", "Snacks"]
LOG_COLUMNS = ["Date", "Meal", "Food", "Quantity", "Serving", "Calories", "Protein_g", "Carbs_g", "Fat_g"]
PROFILE_COLUMNS = ["Age", "Sex", "Height_cm", "Weight_kg", "Activity", "Goal", "Pregnant"]

def ensure_workbook():
    if not DATA_FILE.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "FoodLog"
        ws.append(LOG_COLUMNS)
        prof = wb.create_sheet("Profile")
        prof.append(PROFILE_COLUMNS)
        wb.save(DATA_FILE)

def read_sheet(sheet):
    ensure_workbook()
    try:
        df = pd.read_excel(DATA_FILE, sheet_name=sheet)
        if sheet == "FoodLog":
            for col in LOG_COLUMNS:
                if col not in df.columns:
                    df[col] = None
            return df[LOG_COLUMNS]
        return df
    except Exception:
        return pd.DataFrame(columns=LOG_COLUMNS if sheet == "FoodLog" else PROFILE_COLUMNS)

def write_sheet(sheet, df):
    ensure_workbook()
    with pd.ExcelWriter(DATA_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df.to_excel(writer, sheet_name=sheet, index=False)

def calculate_bmr(age, sex, weight, height):
    if sex == "Male":
        return 10 * weight + 6.25 * height - 5 * age + 5
    return 10 * weight + 6.25 * height - 5 * age - 161

def add_food_row(food_name, meal, qty, selected_date):
    row = next(x for x in FOODS if x[0] == food_name)
    _, category, serving, kcal, protein, carbs, fat = row
    return {
        "Date": selected_date.isoformat(), "Meal": meal, "Food": food_name,
        "Quantity": float(qty), "Serving": serving,
        "Calories": round(kcal * qty), "Protein_g": round(protein * qty, 1),
        "Carbs_g": round(carbs * qty, 1), "Fat_g": round(fat * qty, 1)
    }

st.set_page_config(page_title="Pakistani Food Nutrition Tracker", page_icon="🥘", layout="wide")
st.title("🥘 Pakistani Food Calorie & Nutrition Tracker")
st.caption("Track meals using familiar Pakistani foods and household portions. Nutrition values are approximate.")

ensure_workbook()
profile_df = read_sheet("Profile")
log_df = read_sheet("FoodLog")

with st.sidebar:
    st.header("Navigation")
    page = st.radio("Choose a section", ["Dashboard & Food Log", "Profile & Targets", "Food Database"])
    st.divider()
    st.caption(f"Data file: {DATA_FILE.name}")

if page == "Profile & Targets":
    st.subheader("Your profile")
    existing = profile_df.iloc[0].to_dict() if not profile_df.empty else {}
    with st.form("profile_form"):
        age = st.number_input("Age (years)", min_value=1, max_value=110, value=int(existing.get("Age", 18) or 18))
        sex = st.selectbox("Sex", ["Male", "Female"], index=0 if existing.get("Sex", "Male") == "Male" else 1)
        height_unit = st.radio("Height unit", ["Centimeters", "Feet and inches"], horizontal=True)
        if height_unit == "Centimeters":
            height_cm = st.number_input("Height (cm)", min_value=80.0, max_value=250.0, value=float(existing.get("Height_cm", 170) or 170))
        else:
            c1, c2 = st.columns(2)
            feet = c1.number_input("Feet", min_value=2, max_value=8, value=5)
            inches = c2.number_input("Inches", min_value=0, max_value=11, value=7)
            height_cm = (feet * 12 + inches) * 2.54
        weight = st.number_input("Weight (kg)", min_value=20.0, max_value=300.0, value=float(existing.get("Weight_kg", 65) or 65))
        activity = st.selectbox("Activity level", list(ACTIVITY_FACTORS.keys()))
        goal = st.selectbox("Goal", ["Maintain Weight", "Gradual Weight Gain", "Gradual Weight Loss"])
        pregnant = st.checkbox("Are you pregnant?", value=bool(existing.get("Pregnant", False)))
        save = st.form_submit_button("Save / Update Profile", type="primary")
    if save:
        if age < 18:
            st.error("This application provides personalized calorie estimates for adults aged 18 and above only. No target has been calculated.")
        elif pregnant:
            st.warning("Personalized calorie targets are not provided during pregnancy. Please seek individualized guidance from a qualified healthcare professional.")
            write_sheet("Profile", pd.DataFrame([{"Age": age, "Sex": sex, "Height_cm": height_cm, "Weight_kg": weight, "Activity": activity, "Goal": goal, "Pregnant": True}]))
            st.success("Profile saved without a personalized calorie target.")
        else:
            new_profile = pd.DataFrame([{"Age": age, "Sex": sex, "Height_cm": height_cm, "Weight_kg": weight, "Activity": activity, "Goal": goal, "Pregnant": False}])
            write_sheet("Profile", new_profile)
            st.success("Profile saved.")
            st.rerun()

    profile_df = read_sheet("Profile")
    if not profile_df.empty:
        p = profile_df.iloc[0]
        st.subheader("Estimated energy calculation")
        if int(p["Age"]) < 18:
            st.info("No personalized calorie target is available for users under 18.")
        elif bool(p["Pregnant"]):
            st.info("No personalized calorie target is provided during pregnancy. Please consult a qualified healthcare professional.")
        else:
            bmr = calculate_bmr(int(p["Age"]), str(p["Sex"]), float(p["Weight_kg"]), float(p["Height_cm"]))
            factor = ACTIVITY_FACTORS[str(p["Activity"])]
            tdee = bmr * factor
            st.markdown("**Mifflin–St Jeor equation**")
            if p["Sex"] == "Male":
                st.write(f"BMR = (10 × {p['Weight_kg']}) + (6.25 × {p['Height_cm']}) − (5 × {p['Age']}) + 5")
            else:
                st.write(f"BMR = (10 × {p['Weight_kg']}) + (6.25 × {p['Height_cm']}) − (5 × {p['Age']}) − 161")
            st.metric("Estimated BMR", f"{bmr:,.0f} kcal/day")
            st.write(f"Activity factor: **{factor}**")
            st.metric("Estimated TDEE", f"{tdee:,.0f} kcal/day")
            st.write(f"Selected goal: **{p['Goal']}**")
            st.caption("TDEE is an estimate, not a medical prescription. This starter app does not automatically apply aggressive calorie deficits or gains. Follow a target recommended by a qualified professional when applicable.")

elif page == "Food Database":
    st.subheader("Pakistani food database")
    food_df = pd.DataFrame(FOODS, columns=["Food", "Category", "Serving", "Calories", "Protein_g", "Carbs_g", "Fat_g"])
    search = st.text_input("Search foods")
    if search:
        food_df = food_df[food_df["Food"].str.contains(search, case=False, na=False)]
    st.dataframe(food_df, use_container_width=True, hide_index=True)
    st.caption("Values are estimates per serving and may vary substantially by recipe and portion.")

else:
    st.subheader("Daily food log")
    chosen_date = st.date_input("Select date", value=date.today())
    day_key = chosen_date.isoformat()
    day_df = log_df[log_df["Date"].astype(str) == day_key].copy() if not log_df.empty else pd.DataFrame(columns=LOG_COLUMNS)

    with st.expander("➕ Add food", expanded=True):
        food_names = [x[0] for x in FOODS]
        with st.form("add_food_form"):
            meal = st.selectbox("Meal", MEALS)
            food_name = st.selectbox("Food", food_names)
            quantity = st.number_input("Quantity (servings)", min_value=0.25, max_value=20.0, value=1.0, step=0.25)
            add = st.form_submit_button("Add food", type="primary")
        if add:
            new_row = add_food_row(food_name, meal, quantity, chosen_date)
            log_df = pd.concat([log_df, pd.DataFrame([new_row])], ignore_index=True)
            write_sheet("FoodLog", log_df)
            st.success(f"Added {food_name} to {meal}.")
            st.rerun()

    day_df = read_sheet("FoodLog")
    day_df = day_df[day_df["Date"].astype(str) == day_key].copy() if not day_df.empty else pd.DataFrame(columns=LOG_COLUMNS)

    if day_df.empty:
        st.info("No foods logged for this date yet.")
    else:
        total_cal = day_df["Calories"].fillna(0).sum()
        total_pro = day_df["Protein_g"].fillna(0).sum()
        total_carb = day_df["Carbs_g"].fillna(0).sum()
        total_fat = day_df["Fat_g"].fillna(0).sum()
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Calories", f"{total_cal:,.0f} kcal")
        c2.metric("Protein", f"{total_pro:.1f} g")
        c3.metric("Carbohydrates", f"{total_carb:.1f} g")
        c4.metric("Fat", f"{total_fat:.1f} g")

        for meal_name in MEALS:
            st.markdown(f"**{meal_name}**")
            meal_df = day_df[day_df["Meal"] == meal_name]
            if meal_df.empty:
                st.caption("No foods logged.")
            else:
                st.dataframe(meal_df[["Food", "Quantity", "Serving", "Calories", "Protein_g", "Carbs_g", "Fat_g"]], use_container_width=True, hide_index=True)

        st.divider()
        st.subheader("Edit or delete a logged item")
        options = {f"{i}: {r['Food']} — {r['Meal']} ({r['Quantity']} serving)": i for i, r in day_df.iterrows()}
        selected_label = st.selectbox("Choose an entry", list(options.keys()))
        selected_index = options[selected_label]
        selected_row = day_df.loc[selected_index]
        a, b, c = st.columns(3)
        with a:
            new_meal = st.selectbox("Meal category", MEALS, index=MEALS.index(selected_row["Meal"]), key="edit_meal")
        with b:
            new_qty = st.number_input("Updated quantity", min_value=0.25, max_value=20.0, value=float(selected_row["Quantity"]), step=0.25)
        with c:
            if st.button("Update entry"):
                replacement = add_food_row(selected_row["Food"], new_meal, new_qty, chosen_date)
                log_df = read_sheet("FoodLog")
                # Locate the original row by its original index in the full dataframe.
                full_idx = log_df[(log_df["Date"].astype(str) == day_key) &
                                  (log_df["Food"] == selected_row["Food"]) &
                                  (log_df["Meal"] == selected_row["Meal"])].index
                if len(full_idx):
                    log_df.loc[full_idx[0], LOG_COLUMNS] = [replacement[col] for col in LOG_COLUMNS]
                    write_sheet("FoodLog", log_df)
                    st.success("Entry updated.")
                    st.rerun()
        if st.button("Delete selected entry", type="secondary"):
            log_df = read_sheet("FoodLog")
            match = log_df[(log_df["Date"].astype(str) == day_key) &
                           (log_df["Food"] == selected_row["Food"]) &
                           (log_df["Meal"] == selected_row["Meal"])]
            if not match.empty:
                log_df = log_df.drop(match.index[0]).reset_index(drop=True)
                write_sheet("FoodLog", log_df)
                st.success("Entry deleted.")
                st.rerun()

        st.subheader("Nutrition by meal")
        chart_data = day_df.groupby("Meal")[["Calories", "Protein_g", "Carbs_g", "Fat_g"]].sum()
        st.bar_chart(chart_data[["Calories"]])
        st.caption("The Excel workbook stores your food log and profile locally on this computer.")
