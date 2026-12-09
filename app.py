"""Simple Calorie Tracker for Pakistani meals.
Streamlit UI + free Groq model for AI help. Data is saved in JSON files.
"""
import json
import os
import re
import uuid
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st
from groq import Groq

# ----------------------------------------------------------------------------
# Settings
# ----------------------------------------------------------------------------
MODEL = "llama-3.1-8b-instant"  # free Groq model (change here if Groq renames it)
DATA_DIR = Path("data")
DATA_DIR.mkdir(exist_ok=True)
MEALS = ["Breakfast", "Lunch", "Dinner", "Snacks"]

ACTIVITY = {
    "Sedentary (desk job, little exercise)": 1.2,
    "Lightly active (exercise 1-3 days/week)": 1.375,
    "Moderately active (exercise 3-5 days/week)": 1.55,
    "Very active (hard exercise 6-7 days/week)": 1.725,
}
GOALS = {
    "Maintain weight": 0,
    "Gradual loss (about 0.5 kg per week)": -500,
    "Gradual gain (about 0.25 kg per week)": 300,
}
MIN_KCAL = {"Female": 1200, "Male": 1500}  # never go below these

BLOCK_MSG = (
    "We can't give a calorie target if you are under 18, or pregnant or "
    "breastfeeding, because your body needs something different. Please talk "
    "to a registered dietitian or your doctor. You can still use this app to "
    "keep a simple food diary."
)

# name: (portion, grams, kcal, protein g, carbs g, fat g)  -- approximate values
FOODS = {
    "Roti (chapati)": ("1 medium roti", 40, 120, 3.6, 23, 1.5),
    "Paratha (plain)": ("1 medium paratha", 80, 260, 5, 33, 12),
    "Aloo paratha": ("1 paratha", 120, 320, 6, 42, 14),
    "Naan": ("1 naan", 90, 260, 8, 45, 5),
    "Puri": ("1 puri", 30, 110, 2, 13, 5.5),
    "Bread slice (white)": ("1 slice", 30, 80, 2.6, 15, 1),
    "Rusk": ("1 piece", 12, 50, 1.2, 8.5, 1.2),
    "Chawal (plain rice)": ("1 cup cooked", 160, 205, 4.3, 45, 0.4),
    "Chicken biryani": ("1 plate", 300, 500, 22, 60, 18),
    "Vegetable pulao": ("1 plate", 250, 380, 8, 55, 14),
    "Khichdi": ("1 plate", 250, 330, 11, 55, 7),
    "Daal chana": ("1 katori", 150, 190, 9, 22, 7),
    "Daal masoor": ("1 katori", 150, 170, 9, 21, 5.5),
    "Daal mash": ("1 katori", 150, 200, 10, 22, 8),
    "Daal moong": ("1 katori", 150, 160, 9, 20, 5),
    "Chana masala": ("1 katori", 150, 240, 10, 30, 9),
    "Chana chaat": ("1 plate", 150, 220, 9, 32, 6),
    "Chicken salan": ("1 katori", 150, 240, 18, 6, 16),
    "Chicken karahi": ("1 serving", 200, 330, 26, 7, 22),
    "Beef salan": ("1 katori", 150, 300, 20, 6, 22),
    "Mutton karahi": ("1 serving", 200, 400, 24, 6, 31),
    "Aloo gosht": ("1 katori", 200, 320, 16, 18, 20),
    "Qeema": ("1 katori", 150, 310, 20, 5, 23),
    "Nihari": ("1 bowl", 250, 450, 28, 8, 34),
    "Haleem": ("1 bowl", 250, 330, 20, 30, 14),
    "Seekh kabab": ("1 piece", 60, 150, 9, 3, 11),
    "Chapli kabab": ("1 piece", 100, 250, 14, 8, 18),
    "Chicken tikka": ("2 pieces", 100, 170, 24, 3, 7),
    "Fried fish": ("1 piece", 120, 250, 20, 8, 15),
    "Chicken roll / shawarma": ("1 roll", 250, 420, 24, 40, 18),
    "Aloo sabzi": ("1 katori", 150, 190, 3, 24, 9),
    "Bhindi": ("1 katori", 120, 130, 3, 10, 9),
    "Saag": ("1 katori", 150, 180, 6, 8, 14),
    "Mixed sabzi": ("1 katori", 150, 140, 3, 14, 8),
    "Dahi (yogurt)": ("1 katori", 150, 95, 5, 7, 5),
    "Raita": ("1 katori", 100, 55, 3, 5, 2.5),
    "Egg (boiled)": ("1 egg", 50, 78, 6.3, 0.6, 5.3),
    "Omelette (2 eggs)": ("1 omelette", 120, 220, 13, 2, 17),
    "Milk (full fat)": ("1 glass", 240, 150, 8, 12, 8),
    "Doodh patti chai": ("1 cup", 200, 110, 3.5, 13, 4.5),
    "Lassi (sweet)": ("1 glass", 250, 220, 7, 35, 6),
    "Samosa": ("1 piece", 60, 160, 3, 18, 9),
    "Pakora": ("4 pieces", 80, 220, 5, 20, 13),
    "Tea biscuits": ("2 biscuits", 20, 95, 1.3, 14, 3.7),
    "Suji halwa": ("1 katori", 100, 280, 3, 40, 12),
    "Kheer": ("1 katori", 150, 230, 6, 34, 8),
    "Gulab jamun": ("1 piece", 40, 150, 2, 22, 6),
    "Banana": ("1 medium", 118, 105, 1.3, 27, 0.4),
    "Apple": ("1 medium", 180, 95, 0.5, 25, 0.3),
    "Mango": ("1 medium", 200, 120, 1.6, 30, 0.7),
    "Kinnow / orange": ("1 medium", 130, 60, 1.2, 15, 0.2),
    "Dates (khajoor)": ("3 dates", 24, 67, 0.6, 18, 0.1),
    "Almonds (badam)": ("10 almonds", 12, 70, 2.5, 2.6, 6),
    "Cooking oil / ghee": ("1 teaspoon", 5, 44, 0, 0, 5),
    "Sugar": ("1 teaspoon", 4, 16, 0, 4, 0),
}


# ----------------------------------------------------------------------------
# Saving and loading (one JSON file per user name)
# ----------------------------------------------------------------------------
def user_file():
    name = st.session_state.get("user", "guest").lower()
    name = re.sub(r"[^a-z0-9_-]", "", name) or "guest"
    return DATA_DIR / f"{name}.json"


def load_data():
    data = {"profile": {}, "custom_foods": {}, "log": {}}
    path = user_file()
    if path.exists():
        try:
            data.update(json.loads(path.read_text()))
        except Exception:
            pass
    return data


def save_data(data):
    user_file().write_text(json.dumps(data, indent=2))


def all_foods(data):
    foods = {
        name: dict(portion=v[0], grams=v[1], kcal=v[2], p=v[3], c=v[4], f=v[5])
        for name, v in FOODS.items()
    }
    for name, v in data["custom_foods"].items():
        foods[f"{name} (custom)"] = v
    return foods


# ----------------------------------------------------------------------------
# Calculations
# ----------------------------------------------------------------------------
def calc_target(p):
    """Mifflin-St Jeor BMR x activity factor +/- goal, with a safe minimum."""
    if not p:
        return None
    if p["age"] < 18 or p.get("pregnant"):
        return {"blocked": True}
    w, h, age = p["weight_kg"], p["height_cm"], p["age"]
    sex_term = 5 if p["sex"] == "Male" else -161
    bmr = 10 * w + 6.25 * h - 5 * age + sex_term
    factor = ACTIVITY[p["activity"]]
    tdee = bmr * factor
    adjust = GOALS[p["goal"]]
    raw = tdee + adjust
    floor = MIN_KCAL[p["sex"]]
    target = round(max(raw, floor))
    return {
        "bmr": bmr, "factor": factor, "tdee": tdee, "adjust": adjust,
        "raw": raw, "floor": floor, "floor_applied": raw < floor,
        "target": target,
        # simple macro split: 20% protein, 50% carbs, 30% fat
        "p": target * 0.20 / 4, "c": target * 0.50 / 4, "f": target * 0.30 / 9,
        "sex_term": sex_term,
    }


def totals(entries):
    t = {"kcal": 0.0, "p": 0.0, "c": 0.0, "f": 0.0}
    for e in entries:
        for k in t:
            t[k] += e[k] * e["qty"]
    return t


# ----------------------------------------------------------------------------
# Groq AI helper (optional - the app works without it)
# ----------------------------------------------------------------------------
def get_key():
    try:
        return st.secrets["GROQ_API_KEY"]
    except Exception:
        return os.environ.get("GROQ_API_KEY")


def ask_groq(system, user, as_json=False):
    key = get_key()
    if not key:
        return None
    try:
        kwargs = dict(
            model=MODEL,
            messages=[{"role": "system", "content": system},
                      {"role": "user", "content": user}],
            temperature=0.3,
            max_tokens=300,
        )
        if as_json:
            kwargs["response_format"] = {"type": "json_object"}
        reply = Groq(api_key=key).chat.completions.create(**kwargs)
        return reply.choices[0].message.content
    except Exception:
        return None


# ----------------------------------------------------------------------------
# Callbacks (buttons that change saved data)
# ----------------------------------------------------------------------------
def delete_entry(day, eid):
    data = load_data()
    data["log"][day] = [e for e in data["log"].get(day, []) if e["id"] != eid]
    save_data(data)


def start_edit(eid):
    st.session_state["editing"] = eid


def stop_edit():
    st.session_state["editing"] = None


def save_edit(day, eid):
    data = load_data()
    for e in data["log"].get(day, []):
        if e["id"] == eid:
            e["meal"] = st.session_state[f"em_{eid}"]
            e["qty"] = float(st.session_state[f"eq_{eid}"])
    save_data(data)
    st.session_state["editing"] = None


def delete_custom(name):
    data = load_data()
    data["custom_foods"].pop(name, None)
    save_data(data)


def add_custom():
    s = st.session_state
    name = s["cf_name"].strip()
    if not name or s["cf_kcal"] <= 0:
        s["cf_msg"] = "Please enter a name and calories for one portion."
        return
    data = load_data()
    data["custom_foods"][name] = dict(
        portion=s["cf_portion"].strip() or "1 portion",
        grams=s["cf_grams"], kcal=s["cf_kcal"],
        p=s["cf_p"], c=s["cf_c"], f=s["cf_f"],
    )
    save_data(data)
    s["cf_msg"] = f"Saved '{name}'. You can now find it in your food log."
    s.update(cf_name="", cf_portion="", cf_grams=100.0, cf_kcal=100.0,
             cf_p=0.0, cf_c=0.0, cf_f=0.0)


def ai_fill():
    s = st.session_state
    if not s["cf_name"].strip():
        s["cf_msg"] = "Type the food name first, then press the AI button."
        return
    reply = ask_groq(
        "You are a nutrition assistant who knows Pakistani home cooking. "
        "Reply ONLY with JSON using the keys grams, kcal, protein, carbs, fat "
        "(numbers for ONE portion).",
        f"Food: {s['cf_name']}. Portion: {s['cf_portion'] or '1 serving'}.",
        as_json=True,
    )
    try:
        r = json.loads(reply)
        s["cf_grams"] = max(float(r["grams"]), 1.0)
        s["cf_kcal"] = max(float(r["kcal"]), 0.0)
        s["cf_p"] = max(float(r["protein"]), 0.0)
        s["cf_c"] = max(float(r["carbs"]), 0.0)
        s["cf_f"] = max(float(r["fat"]), 0.0)
        s["cf_msg"] = "AI estimate filled in. Please check the numbers, then save."
    except Exception:
        s["cf_msg"] = "AI is not available right now. Please type the values yourself."


# ----------------------------------------------------------------------------
# Pages
# ----------------------------------------------------------------------------
def show_target(t):
    if not t:
        st.info("Save your profile to see your daily target.")
        return
    if t.get("blocked"):
        st.warning(BLOCK_MSG)
        return
    st.subheader("Your daily target")
    st.metric("Calories per day", f"{t['target']:,} kcal")
    with st.expander("See how this was calculated", expanded=True):
        p = st.session_state.get("last_profile", {})
        sign = "+ 5" if t["sex_term"] == 5 else "− 161"
        st.markdown(
            f"""
**Step 1: Basal metabolic rate (Mifflin-St Jeor)**  
`10 × {p['weight_kg']:g} kg + 6.25 × {p['height_cm']:.0f} cm − 5 × {p['age']} {sign} = {t['bmr']:,.0f} kcal`

**Step 2: Add your activity** (factor {t['factor']})  
`{t['bmr']:,.0f} × {t['factor']} = {t['tdee']:,.0f} kcal` (calories you use in a day)

**Step 3: Add your goal** ({t['adjust']:+d} kcal)  
`{t['tdee']:,.0f} {t['adjust']:+d} = {t['raw']:,.0f} kcal`

**Step 4: Safety check**  
Daily intake is never set below {t['floor']:,} kcal.
{"Your result was lower, so the safe minimum is used." if t['floor_applied'] else "Your result is above this minimum."}

**Macro goals** (20% protein, 50% carbs, 30% fat):
protein {t['p']:.0f} g · carbs {t['c']:.0f} g · fat {t['f']:.0f} g
"""
        )


def page_profile(data):
    st.header("Your profile")
    p = data["profile"]
    age = st.number_input("Age (years)", 1, 100, int(p.get("age", 30)))
    sex = st.selectbox("Sex (used by the formula)", ["Female", "Male"],
                       index=["Female", "Male"].index(p.get("sex", "Female")))
    pregnant = False
    if sex == "Female":
        pregnant = st.checkbox("I am pregnant or breastfeeding",
                               value=p.get("pregnant", False))
    unit = st.radio("Height unit", ["cm", "ft / in"], horizontal=True)
    if unit == "cm":
        height = st.number_input("Height (cm)", 100.0, 230.0,
                                 float(p.get("height_cm", 165.0)), 1.0)
    else:
        total_in = p.get("height_cm", 165.0) / 2.54
        c1, c2 = st.columns(2)
        ft = c1.number_input("Feet", 3, 7, int(total_in // 12))
        inch = c2.number_input("Inches", 0, 11, min(11, int(round(total_in % 12))))
        height = (ft * 12 + inch) * 2.54
    weight = st.number_input("Weight (kg)", 20.0, 300.0,
                             float(p.get("weight_kg", 65.0)), 0.5)
    acts = list(ACTIVITY)
    activity = st.selectbox("Activity level", acts,
                            index=acts.index(p["activity"]) if p.get("activity") in acts else 0)
    goals = list(GOALS)
    goal = st.selectbox("Goal", goals,
                        index=goals.index(p["goal"]) if p.get("goal") in goals else 0)

    if st.button("💾 Save profile"):
        data["profile"] = dict(age=age, sex=sex, pregnant=pregnant,
                               height_cm=height, weight_kg=weight,
                               activity=activity, goal=goal)
        save_data(data)
        st.success("Profile saved.")

    st.session_state["last_profile"] = data["profile"]
    show_target(calc_target(data["profile"]))


def render_entry(day, e):
    eid = e["id"]
    with st.container(border=True):
        if st.session_state.get("editing") == eid:
            st.write(f"**{e['food']}**")
            st.selectbox("Meal", MEALS, index=MEALS.index(e["meal"]), key=f"em_{eid}")
            st.number_input("Portions", 0.25, 20.0, float(e["qty"]), 0.25, key=f"eq_{eid}")
            c1, c2 = st.columns(2)
            c1.button("Save", key=f"sv_{eid}", on_click=save_edit, args=(day, eid))
            c2.button("Cancel", key=f"cn_{eid}", on_click=stop_edit)
        else:
            st.write(f"**{e['food']}**: {e['qty']:g} × {e['portion']} "
                     f"· {round(e['kcal'] * e['qty'])} kcal")
            c1, c2 = st.columns(2)
            c1.button("✏️ Edit", key=f"ed_{eid}", on_click=start_edit, args=(eid,))
            c2.button("🗑️ Delete", key=f"dl_{eid}", on_click=delete_entry, args=(day, eid))


def page_log(data):
    st.header("Food log")
    day = st.date_input("Date", date.today()).isoformat()
    foods = all_foods(data)

    st.subheader("Add food")
    meal = st.selectbox("Meal", MEALS)
    name = st.selectbox("Food (type to search)", list(foods))
    qty = st.number_input("Number of portions", 0.25, 20.0, 1.0, 0.25)
    f = foods[name]
    st.caption(f"1 portion = {f['portion']} ({f['grams']:g} g). "
               f"You are adding about {round(f['kcal'] * qty)} kcal.")
    if st.button("➕ Add to log"):
        data["log"].setdefault(day, []).append(dict(
            id=uuid.uuid4().hex[:8], meal=meal, food=name, portion=f["portion"],
            qty=qty, kcal=f["kcal"], p=f["p"], c=f["c"], f=f["f"]))
        save_data(data)
        st.success("Added.")

    entries = data["log"].get(day, [])
    if not entries:
        st.info("Nothing logged for this day yet. Every meal you add helps!")
    for meal_name in MEALS:
        items = [e for e in entries if e["meal"] == meal_name]
        if items:
            st.subheader(meal_name)
            for e in items:
                render_entry(day, e)


def page_custom(data):
    st.header("My own foods")
    for k, v in {"cf_name": "", "cf_portion": "", "cf_grams": 100.0, "cf_kcal": 100.0,
                 "cf_p": 0.0, "cf_c": 0.0, "cf_f": 0.0}.items():
        st.session_state.setdefault(k, v)
    msg = st.session_state.pop("cf_msg", None)
    if msg:
        st.info(msg)

    st.text_input("Food name", key="cf_name", placeholder="e.g. Chicken korma")
    st.text_input("Portion", key="cf_portion", placeholder="e.g. 1 katori")
    st.button("✨ Estimate with AI (Groq)", on_click=ai_fill)
    c1, c2 = st.columns(2)
    c1.number_input("Grams", min_value=1.0, step=1.0, key="cf_grams")
    c2.number_input("Calories (kcal)", min_value=0.0, step=5.0, key="cf_kcal")
    c3, c4, c5 = st.columns(3)
    c3.number_input("Protein (g)", min_value=0.0, step=0.5, key="cf_p")
    c4.number_input("Carbs (g)", min_value=0.0, step=0.5, key="cf_c")
    c5.number_input("Fat (g)", min_value=0.0, step=0.5, key="cf_f")
    st.button("💾 Save food", on_click=add_custom)

    if data["custom_foods"]:
        st.subheader("Saved foods")
        for name, v in data["custom_foods"].items():
            with st.container(border=True):
                st.write(f"**{name}**: {v['portion']} ({v['grams']:g} g) · "
                         f"{v['kcal']:g} kcal · P {v['p']:g} · C {v['c']:g} · F {v['f']:g}")
                st.button("🗑️ Delete", key=f"dc_{name}", on_click=delete_custom, args=(name,))


def page_dashboard(data):
    st.header("Dashboard")
    day = st.date_input("Date", date.today())
    entries = data["log"].get(day.isoformat(), [])
    t = totals(entries)
    tgt = calc_target(data["profile"])
    has_target = bool(tgt) and not tgt.get("blocked")

    if tgt and tgt.get("blocked"):
        st.warning(BLOCK_MSG)
    elif not tgt:
        st.info("Add your profile to see a daily target.")

    if has_target:
        remaining = tgt["target"] - t["kcal"]
        c1, c2, c3 = st.columns(3)
        c1.metric("Eaten", f"{round(t['kcal'])} kcal")
        c2.metric("Target", f"{tgt['target']} kcal")
        if remaining >= 0:
            c3.metric("Remaining", f"{round(remaining)} kcal")
        else:
            c3.metric("Above target by", f"{round(-remaining)} kcal")
            st.info("You are a little above today's target. That's okay. "
                    "One day doesn't define your progress, and tomorrow is a fresh start.")
        st.progress(min(t["kcal"] / tgt["target"], 1.0))
    else:
        st.metric("Eaten", f"{round(t['kcal'])} kcal")

    st.subheader("Macros")
    cols = st.columns(3)
    for col, (label, key) in zip(cols, [("Protein", "p"), ("Carbs", "c"), ("Fat", "f")]):
        if has_target:
            col.metric(label, f"{t[key]:.0f} / {tgt[key]:.0f} g")
            col.progress(min(t[key] / tgt[key], 1.0))
        else:
            col.metric(label, f"{t[key]:.0f} g")

    st.subheader("Last 7 days")
    days = [day - timedelta(days=i) for i in range(6, -1, -1)]
    rows = {"Calories eaten": [round(totals(data["log"].get(d.isoformat(), []))["kcal"])
                               for d in days]}
    if has_target:
        rows["Daily target"] = [tgt["target"]] * 7
    st.line_chart(pd.DataFrame(rows, index=pd.to_datetime(days)))

    st.subheader("Friendly tip")
    if st.button("💬 Get a tip from AI"):
        if not entries:
            st.info("Log a meal first, then ask for a tip.")
        else:
            foods = ", ".join(f"{e['food']} x{e['qty']:g}" for e in entries)
            tip = ask_groq(
                "You are a kind, encouraging nutrition coach for people who eat "
                "Pakistani home food. Reply in 2-3 short sentences. Never shame, "
                "scold or use guilt. Do not give medical advice. Suggest one simple, "
                "realistic idea using everyday foods (e.g. dahi, daal, sabzi, fruit).",
                f"Today I ate: {foods}. Total about {round(t['kcal'])} kcal, "
                f"protein {t['p']:.0f} g, carbs {t['c']:.0f} g, fat {t['f']:.0f} g.",
            )
            st.info(tip or "AI tips are not available right now. Please check the Groq key.")


# ----------------------------------------------------------------------------
# App
# ----------------------------------------------------------------------------
st.set_page_config(page_title="Calorie Tracker", page_icon="🥗", layout="centered")

# Large buttons. Colours come from the Streamlit theme, so light/dark both work.
st.markdown(
    """
<style>
.stButton > button, .stDownloadButton > button {
    width: 100%; min-height: 3rem; font-size: 1.1rem; border-radius: 12px;
}
[data-testid="stMetricValue"] { font-size: 1.8rem; }
</style>
""",
    unsafe_allow_html=True,
)

st.sidebar.title("🥗 Calorie Tracker")
st.sidebar.text_input("Your name (keeps your data separate)", value="guest", key="user")
data = load_data()

with st.sidebar.expander("Backup my data"):
    st.download_button("⬇️ Download backup", json.dumps(data, indent=2),
                       file_name="calorie_backup.json", mime="application/json")
    upload = st.file_uploader("Restore from a backup file", type="json")
    if upload and st.button("Restore"):
        try:
            new = json.load(upload)
            save_data({"profile": new.get("profile", {}),
                       "custom_foods": new.get("custom_foods", {}),
                       "log": new.get("log", {})})
            st.rerun()
        except Exception:
            st.error("That file doesn't look like a backup from this app.")

st.title("🥗 Calorie Tracker")
page = st.radio("Menu", ["📊 Dashboard", "🍽️ Food log", "➕ My foods", "👤 Profile"],
                horizontal=True, label_visibility="collapsed")

if page.endswith("Dashboard"):
    page_dashboard(data)
elif page.endswith("Food log"):
    page_log(data)
elif page.endswith("My foods"):
    page_custom(data)
else:
    page_profile(data)

st.caption("Calories and nutrients are approximate and for general guidance only. "
           "This app is not medical advice.")
