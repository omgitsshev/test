"""
meal_planner_sheets.py
======================
Writes the meal planner directly to Google Sheets, replacing the openpyxl
Excel export.  All formatting (colours, merges, borders, column widths) is
reproduced via the Sheets API v4.

Requires:
    pip install google-api-python-client google-auth openpyxl

Setup (one-time):
    1. Go to https://console.cloud.google.com and create / select a project.
    2. Enable the Google Sheets API for that project.
    3. Create a Service Account (IAM & Admin → Service Accounts), then create
       and download a JSON key.  Save it next to this script.
    4. Set CREDENTIALS_FILE to the path of that JSON key file.
    5. Create a blank Google Spreadsheet and paste its ID into SPREADSHEET_ID
       (the long string in the URL between /d/ and /edit).
    6. In Google Sheets, click Share and add the service account's email address
       (found in the JSON key as "client_email") as an Editor.

Usage:
    python meal_planner_sheets.py

The script will clear the spreadsheet, then recreate every sheet from scratch.
"""

import os
import re
from openpyxl import load_workbook
from googleapiclient.discovery import build
from google.oauth2.service_account import Credentials

# ═══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════════════

CREDENTIALS_FILE = "credentials.json"   # path to your service account JSON key
SPREADSHEET_ID   = "YOUR_SPREADSHEET_ID_HERE"
SOURCE_FILE      = "recipe_list.xlsx"   # original recipe spreadsheet (for Recipe List sheet)

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

# ═══════════════════════════════════════════════════════════════════════════════
# COLOUR PALETTE  (hex strings, same as the original script)
# ═══════════════════════════════════════════════════════════════════════════════

DARK_GREEN  = "2D6A4F"; MID_GREEN   = "52B788"; LIGHT_GREEN = "D8F3DC"; PALE_GREEN  = "F0FAF2"
DARK_BLUE   = "1B4F72"; LIGHT_BLUE  = "D6EAF8"; PALE_BLUE   = "EBF5FB"
AMBER       = "F0A500"; LIGHT_AMBER = "FEF3CD"; PALE_AMBER  = "FFFBF0"
TEAL        = "1A535C"; LIGHT_TEAL  = "D5EEF0"; PALE_TEAL   = "EEF8F9"
WHITE       = "FFFFFF"; LIGHT_GREY  = "F2F2F2"; DARK_GREY   = "4A4A4A"
LINK_BLUE   = "1A6EA8"

# ═══════════════════════════════════════════════════════════════════════════════
# SENTENCE CASE  (identical to original)
# ═══════════════════════════════════════════════════════════════════════════════

PROPER_NOUNS = {
    "indian","sri","lankan","vietnamese","japanese","korean","indonesian","thai",
    "chinese","greek","british","irish","italian","french","african","moroccan",
    "ethiopian","tunisian","jamaican","caribbean","mexican","american","polish",
    "spanish","cajun","punjabi","kashmiri","hyderabadi","kannada","mediterranean",
    "european","asian","israeli",
    "tteokbokki","tantanmen","katsu","gochujang","kimchi","toum","berbere",
    "injera","pastitsio","pierogi","perogi","tzatziki","misir","shiro",
    "gomen","fasolia","nasi","goreng","tteok","jambalaya","minestrone",
    "pho","freekeh",
}
KEEP_UPPER = {"bbq", "usa"}

def sentence_case(text):
    if not text or not isinstance(text, str):
        return text
    text = text.strip()
    words = re.split(r"(\s+)", text)
    result = []
    first_done = False
    for token in words:
        if not token.strip():
            result.append(token); continue
        m = re.match(r"^([^a-zA-Z]*?)([a-zA-Z].*)$", token)
        if not m:
            result.append(token)
            if token.strip(): first_done = True
            continue
        prefix, word_part = m.group(1), m.group(2)
        lower_word = word_part.lower()
        core = re.sub(r"[^a-z]", "", lower_word)
        if core in KEEP_UPPER:
            result.append(prefix + word_part.upper())
        elif core in PROPER_NOUNS:
            result.append(prefix + word_part[0].upper() + word_part[1:].lower())
        elif not first_done:
            result.append(prefix + word_part[0].upper() + word_part[1:].lower())
        else:
            result.append(prefix + lower_word)
        first_done = True
    return "".join(result)

# ═══════════════════════════════════════════════════════════════════════════════
# CATEGORY MAP  (identical to original)
# ═══════════════════════════════════════════════════════════════════════════════

CATEGORY_MAP = {
    "chilli":                                     "Favourite",
    "black bean chilli":                          "Favourite",
    "west african peanut soup":                   "Favourite",
    "gambian peanut stew":                        "Favourite",
    "peanut and sweet potato stew":               "Favourite",
    "lentil soup":                                "Favourite",
    "red lentil / golden glow soup":              "Favourite",
    "vegan pastitsio":                            "Favourite",
    "pasta e fagioli (italian pasta and beans)":  "Favourite",
    "pasta e fagioli":                            "Favourite",
    "lentil bolognese":                           "Favourite",
    "harissa chickpea stew":                      "Favourite",
    "chickpea (harrissa) stew":                   "Favourite",
    "sweet potato and chickpea curry":            "Favourite",
    "creamy cajun pasta":                         "Old Favourite",
    "jamaican stew":                              "Old Favourite",
    "chana dal":                                  "Old Favourite",
    "greek-inspired chickpea stew":               "Old Favourite",
    "khatte chole":                               "Old Favourite",
    "kung pao beans":                             "Old Favourite",
    "kung pao tofu":                              "Old Favourite",
    "tantanmen":                                  "Old Favourite",
    "dahl fry":                                   "Old Favourite",
    "pasta salad":                                "Old Favourite",
    "kale, leek and butterbean stew":             "Old Favourite",
    "kale, leek & butterbean stew":               "Old Favourite",
    "roasted broccoli & cheddar":                 "Old Favourite",
    "panang curry":                               "Old Favourite",
    "feta salad":                                 "Old Favourite",
    "peri peri tray bake":                        "Popular",
    "gunpowder potatoes":                         "Popular",
    "shakshuka":                                  "Popular",
    "black bean tacos":                           "Popular",
    "vegan jambalaya":                            "Out of Rotation",
    "baked hummus pasta":                         "Out of Rotation",
    "gado gado":                                  "Out of Rotation",
    "salt & pepper tofu":                         "Out of Rotation",
    "salt and pepper tofu":                       "Out of Rotation",
    "slow cooker moroccan stew":                  "Out of Rotation",
    "vegan stew with cheesy dumplings":           "Out of Rotation",
    "hearty white bean caesar salad bowls":       "Out of Rotation",
    "lentil & almond curry":                      "Out of Rotation",
    "lentil and almond curry":                    "Out of Rotation",
}

def get_category(name):
    key = re.sub(r"\s+", " ", name.strip().lower())
    key = re.sub(r"\s*[\(\[]?x\s*\d+[\)\]]?", "", key).strip()
    return CATEGORY_MAP.get(key, "")

# ═══════════════════════════════════════════════════════════════════════════════
# PREP TIMES  (identical to original)
# ═══════════════════════════════════════════════════════════════════════════════

PREP_TIMES = {
    4:45, 5:35, 6:40, 7:35, 8:20, 9:45, 10:50, 11:60, 12:55, 13:40, 14:45, 15:40,
    17:10, 18:10, 19:15, 20:15, 21:10, 22:15, 23:15, 24:10, 25:15, 26:10, 27:5, 28:10, 29:10,
    31:20, 32:20,
    34:35, 35:30, 36:40, 37:55, 38:35, 39:40, 40:55, 41:35, 42:35, 43:60,
    44:35, 45:35, 46:40, 47:50, 48:55, 49:45, 50:20, 51:40, 52:40, 53:40,
    54:35, 55:35, 56:50, 57:25, 58:20, 59:40, 60:40, 61:30, 62:20, 63:35,
    64:30, 65:50, 66:40, 67:40, 68:25,
    70:10, 71:10, 72:25,
    74:35, 75:40,
    77:45, 78:40, 79:15,
    81:30, 82:25, 83:30, 84:30, 85:35, 86:25,
    88:25, 89:10, 90:30,
    92:30, 93:25, 94:35, 95:35,
    97:35, 98:25, 99:30, 100:25, 101:15,
    103:60, 104:30, 105:10, 106:20, 107:60, 108:30, 109:90, 110:50, 111:40, 112:40,
    114:40, 115:10, 116:35, 117:60,
    119:60, 120:60, 121:55,
    123:75, 124:15, 125:40, 126:30, 127:25, 128:50, 129:30, 130:30, 131:20,
    132:35, 133:20, 134:35, 135:45, 136:30, 137:30,
    139:40, 140:20, 141:30, 142:30, 143:35, 144:40, 145:35, 146:25, 147:15,
    148:25, 149:15, 150:20, 151:30, 152:20,
    154:45, 155:40, 156:45, 157:30, 158:40, 159:50,
    161:45, 162:50, 163:5,
    165:50, 166:15, 167:45, 168:30, 169:40,
    171:35, 172:30, 173:40, 174:45, 175:35, 176:35, 177:30, 178:45, 179:30,
    180:35, 181:30, 182:None,
    184:20, 185:15, 186:15, 187:20, 188:15, 189:15, 190:20, 191:25, 192:20, 193:30,
    195:15, 196:5, 197:40, 198:15, 199:15, 200:25, 201:35, 202:25, 203:25,
    204:30, 205:20, 206:40, 207:10, 208:15, 209:20, 210:20, 211:10, 212:20,
    213:20, 214:15, 215:25,
    217:5, 218:10, 219:15, 220:30, 221:10, 222:5,
}

# ═══════════════════════════════════════════════════════════════════════════════
# CUISINE TABS  (identical to original)
# ═══════════════════════════════════════════════════════════════════════════════

CUISINE_TABS = [
    ("Trials",                    "Trials / To try",              "5A5A5A"),
    ("Lunch Ideas",               "Lunch ideas",                  "3A7B6B"),
    ("Slow Cooker",               "Slow cooker",                  "4A6B4A"),
    ("IndianSri Lankan",          "Indian & Sri Lankan",          "7B4F2E"),
    ("East Asian",                "East Asian",                   "1A535C"),
    ("Vietnamese",                "Vietnamese",                   "2E7B4F"),
    ("Japanese",                  "Japanese",                     "8B1A4A"),
    ("Korean",                    "Korean",                       "5B3A8B"),
    ("Indonesian",                "Indonesian",                   "7B6B1A"),
    ("Thai",                      "Thai",                         "1A6B7B"),
    ("Chinese",                   "Chinese",                      "8B1A1A"),
    ("European Misc.",            "European (misc.)",             "3A5A8B"),
    ("Greek",                     "Greek",                        "1A4A8B"),
    ("BritishIrish",              "British & Irish",              "4A6B3A"),
    ("ItalianPasta",              "Italian & pasta",              "8B4A1A"),
    ("African",                   "African",                      "6B3A1A"),
    ("USA",                       "American",                     "3A3A8B"),
    ("Mexican",                   "Mexican",                      "6B5A1A"),
    ("Caribbean",                 "Caribbean",                    "1A6B5A"),
    ("Soups",                     "Soups",                        "3A6B7B"),
    ("Baking",                    "Baking",                       "7B4A6B"),
    ("Light meals  snacks  sides","Light meals, snacks & sides",  "6B5A3A"),
    ("Sauces & Dressings",        "Sauces & dressings",           "4A4A6B"),
]

# ═══════════════════════════════════════════════════════════════════════════════
# WEEKLY PLAN DATA  (identical to original)
# ═══════════════════════════════════════════════════════════════════════════════

WEEKLY_PLANS = [

    {
        "sheet_name": "25.03.26",
        "title": "Week of 25 March 2026",
        "mains": [
            ("Black bean tacos",        "Mexican",   30,16,"Yes","Beans & tofu",
             "https://playswellwithbutter.com/crispy-black-bean-tacos/","Add scrambled tofu"),
            ("Harissa chickpea stew",   "N African", 30,16,"Yes","Chickpeas",
             "https://www.lazycatkitchen.com/vegan-chickpea-stew/",""),
            ("Golden soup",             "Middle E",  30,16,"Yes","Lentils & tofu",
             "https://realfoodwholelife.com/recipes/best-golden-glow-red-lentil-soup/","Add silken tofu"),
            ("Quick dal",               "Indian",    30,16,"Yes","Lentils",
             "https://sandhyahariharan.co.uk/lentil-dahl/#recipe",""),
            ("Shakshuka",               "Middle E",  25, 2,"No", "Eggs",
             "https://www.themediterraneandish.com/shakshuka-recipe/",""),
            ("Mashed white beans on toast","European",15,4,"No","Beans & egg",
             "https://www.thefullhelping.com/smashed-garlic-tahini-white-bean-salad-toast/",""),
            ("Omelette and salad",      "",          20, 2,"No","Eggs","",""),
        ],
        "lunches": [
            ("Jacket potato with cottage cheese","",10,"","No","","",""),
            ("Grain bowls (lentils / quinoa)",   "", 5,"","No","","","Use batch-cooked grains"),
            ("Roasted veg",                      "", 5,"","Yes","","","Cook & freeze at weekend"),
            ("Pre-cooked lentils",               "", 5,"","Yes","","",""),
            ("Falafels",                         "", 5,"","No", "","","Shop-bought"),
            ("Quorn products",                   "",10,"","No", "","",""),
        ],
        "plan": [
            ("Sunday",   "Grain bowls",     "Black bean tacos",       "Batch cook: tacos, golden soup, dal, harissa stew"),
            ("Monday",   "Jacket potatoes", "Golden soup",            ""),
            ("Tuesday",  "Leftovers",       "Quick dal",              ""),
            ("Wednesday","Grain bowls",     "Harissa chickpea stew",  ""),
            ("Thursday", "Leftovers",       "Shakshuka",              ""),
            ("Friday",   "Jacket potatoes", "Mashed white beans on toast",""),
            ("Saturday", "Grain bowls",     "Omelette and salad",     ""),
        ],
        "schedule": [
            ("Session A","Sunday","Quick dal × 8","8","~45 min","Wed dinner","4 portions","Serve with naan"),
            ("Session B","Sunday","Harissa chickpea stew × 8","8","~35 min","Wed dinner","4–6 portions","Serve with rice"),
            ("Session C","Sunday","West African peanut stew × 8","8","~40 min","Sat dinner","4 portions","Run lentils in second pot"),
        ],
        "ingredients": [
            ("Red lentils",      "1 bag (500g)","Quick dal","Dry / tins"),
            ("Tinned tomatoes",  "4 tins",      "Dal, harissa stew, ribollita, quesadillas","Dry / tins"),
            ("Tinned chickpeas", "2 tins",      "Harissa chickpea stew","Dry / tins"),
        ],
    },

    {
        "sheet_name": "15.04.26",
        "title": "Week of 15 April 2026",
        "mains": [
            ("Quick dal",                "Indian",    30, 8,"Yes","Lentils",
             "https://sandhyahariharan.co.uk/lentil-dahl/#recipe","Session A — batch cook Wed"),
            ("Lemon orzo with spinach and feta","Italian",20,4,"No","Feta & lentils",
             "https://www.lazycatkitchen.com/lemon-orzo/",""),
            ("Harissa chickpea stew",    "N African", 35, 8,"Yes","Chickpeas",
             "https://www.lazycatkitchen.com/vegan-chickpea-stew/","Session B — batch cook Fri"),
            ("West African peanut stew", "W African", 40, 8,"Yes","Peanuts & beans",
             "https://rainbowplantlife.com/vegan-west-african-peanut-stew/","Session C — batch cook Sat"),
            ("Ribollita",                "Italian",   40, 6,"Yes","White beans",
             "https://www.connoisseurusveg.com/ribollita/","Freeze base without bread"),
            ("Omelette and salad",       "",          20, 2,"No","Eggs","","Fridge clear-out"),
        ],
        "lunches": [
            ("Jacket potato with cottage cheese","",10,"","No","","",""),
            ("Dal grain bowl","",10,"","No","","","Reheat dal + spinach + lemon"),
            ("Orzo leftovers","", 5,"","No","","","Eat cold or reheat"),
            ("Bean and cheese quesadillas","",15,"","No","","","Uses pantry beans — Ronan-friendly"),
            ("Couscous salad","",15,"","No","","","Use up any remaining veg"),
            ("From freezer (dal / harissa / peanut stew)","",10,"","No","","","Reheat with flatbread or rice"),
            ("Ribollita from freezer","",10,"","No","","","Toast bread alongside"),
        ],
        "plan": [
            ("Wednesday", "Jacket potato with cottage cheese","Quick dal with naan",          "Batch cook session A: dal × 8"),
            ("Thursday",  "Dal grain bowl",                  "Lemon orzo with spinach & feta",""),
            ("Friday",    "Orzo leftovers",                  "Harissa chickpea stew",         "Batch cook session B: harissa stew × 8"),
            ("Saturday",  "Bean and cheese quesadillas",     "West African peanut stew",      "Batch cook session C: peanut stew × 8 + plain lentils"),
            ("Sunday",    "Couscous salad",                  "Ribollita",                     "New recipe — freeze base without bread"),
            ("Monday",    "Dal from freezer",                "West African peanut stew from freezer","Rice from scratch"),
            ("Tuesday",   "Ribollita from freezer",          "Omelette and salad",            "Fridge clear-out"),
        ],
        "schedule": [
            ("Session A","Wednesday evening","Quick dal",             "8","~45 min","Wed dinner + Thu lunch","4 portions","Make naan alongside or use shop-bought"),
            ("Session B","Friday evening",   "Harissa chickpea stew", "8","~35 min","Fri dinner",            "4–6 portions","Serve with rice — cook separately"),
            ("Session C","Saturday",         "West African peanut stew","8","~40 min","Sat dinner",          "4 portions","Run plain lentils in second pot simultaneously"),
            ("Session D","Sunday evening",   "Ribollita",             "6","~40 min","Sun dinner",            "4 portions","Freeze base only — add fresh toasted bread on reheating"),
        ],
        "ingredients": [
            ("Red lentils",          "1 bag (500g)", "Quick dal","Dry / tins"),
            ("Tinned tomatoes",      "4 tins",       "Dal, harissa stew, ribollita, quesadillas","Dry / tins"),
            ("Tinned chickpeas",     "2 tins",       "Harissa chickpea stew × 2 tins — no waste","Dry / tins"),
            ("Tinned white beans",   "2 tins",       "Ribollita × 2 tins — no waste","Dry / tins"),
            ("Tinned kidney or black beans","1 tin", "Bean and cheese quesadillas","Dry / tins"),
            ("Orzo",                 "300g",         "Lemon and feta orzo","Dry / tins"),
            ("Couscous",             "200g",         "Couscous salad","Dry / tins"),
            ("Peanut butter",        "4 tbsp",       "West African peanut stew","Dry / tins"),
            ("Harissa paste",        "2–3 tbsp",     "Harissa chickpea stew","Dry / tins"),
            ("Vegetable stock",      "2 litres",     "Dal, ribollita, peanut stew","Dry / tins"),
            ("Naan bread",           "4–6",          "With dal (Wed dinner)","Dry / tins"),
            ("Crusty bread",         "1 loaf",       "Ribollita — freeze base, serve bread alongside","Dry / tins"),
            ("Tortilla wraps",       "4–6",          "Quesadillas","Dry / tins"),
            ("Onions",               "4–5 large",    "Dal, harissa stew, peanut stew, ribollita","Produce"),
            ("Garlic",               "1 full bulb",  "Dal, harissa stew, peanut stew, ribollita, orzo","Produce"),
            ("Fresh ginger",         "Thumb-sized",  "Dal, peanut stew","Produce"),
            ("Spinach",              "1 large bag",  "Dal grain bowl (Thu), lemon orzo (Thu dinner), couscous salad (Sun)","Produce"),
            ("Kale or cavolo nero",  "1 small bag",  "Ribollita","Produce"),
            ("Peppers",              "2",            "Couscous salad, harissa stew (optional)","Produce"),
            ("Carrots",              "3",            "Ribollita, couscous salad","Produce"),
            ("Celery",               "2–3 sticks",   "Ribollita","Produce"),
            ("Lemon",                "3",            "Lemon orzo (2), dal grain bowl (1)","Produce"),
            ("Cherry tomatoes",      "1 punnet",     "Couscous salad","Produce"),
            ("Spring onions",        "1 bunch",      "Couscous salad, quesadillas","Produce"),
            ("Eggs",                 "2",            "Omelette (Tue)","Dairy / fridge"),
            ("Feta",                 "1 block (200g)","Lemon orzo, couscous salad","Dairy / fridge"),
            ("Cottage cheese",       "1 pot",        "Jacket potato (Wed lunch)","Dairy / fridge"),
            ("Cheddar",              "Small block",  "Quesadillas","Dairy / fridge"),
            ("Parmesan rind (optional)","1 piece",   "Ribollita — adds depth","Dairy / fridge"),
            ("Cumin seeds",          "In stock",     "Dal","Spices / pantry"),
            ("Coriander (ground)",   "In stock",     "Dal, harissa stew","Spices / pantry"),
            ("Turmeric",             "In stock",     "Dal","Spices / pantry"),
            ("Garam masala",         "In stock",     "Dal","Spices / pantry"),
            ("Smoked paprika",       "In stock",     "Harissa stew, peanut stew","Spices / pantry"),
            ("Chilli flakes",        "In stock",     "Ribollita, harissa stew","Spices / pantry"),
            ("Rosemary / thyme",     "In stock",     "Ribollita","Spices / pantry"),
            ("Bay leaves",           "In stock",     "Ribollita","Spices / pantry"),
            ("Rice",                 "In stock",     "With harissa stew (Fri), peanut stew (Sat/Mon)","Spices / pantry"),
        ],
    },

    {
        "sheet_name": "12.06.26",
        "title": "Week of 12 June 2026",
        "mains": [
            ("Mango and black bean tacos","Mexican",  20, 4,"No", "Black beans","",
             "New recipe — see recipe card in chat"),
            ("Lemon and feta orzo",       "Italian",  20, 4,"No", "Feta & butter beans",
             "https://www.lazycatkitchen.com/lemon-orzo/","Add 1 tin butter beans + frozen peas"),
            ("Sweet potato & chickpea curry","Indian",40, 8,"Yes","Chickpeas","",
             "Session B — batch cook Sunday"),
            ("Tantanmen (noodle soup)",   "Japanese", 40, 2,"No", "Tofu","",
             "Old favourite — last made Oct 2024"),
            ("Salt and pepper tofu",      "Chinese",  25, 2,"No", "Tofu","",
             "Out of rotation since Nov 2023"),
            ("Peri peri traybake",        "Portuguese/African",40,4,"No","Tofu / Quorn","",
             "Popular recipe — not recently made"),
            ("Creamy Cajun pasta",        "American", 30, 4,"No", "Beans & dairy","",
             "Old favourite — last made Feb 2025"),
        ],
        "lunches": [
            ("Coronation chickpea wraps","",10,"","No","","","New recipe — make double batch, lasts 2 days"),
            ("Tabbouleh with pitta and hummus","",20,"","No","","","Bulgur wheat soaks cold — no cooking. New recipe."),
            ("Sweet potato curry reheat","",10,"","No","","","From Sunday's batch"),
            ("Orzo leftovers","", 5,"","No","","","Good warm or cold"),
            ("Greek white bean salad","",10,"","No","","","No cook — new recipe"),
            ("Peri peri traybake leftovers","",5,"","No","","","Reheat or eat cold in a wrap"),
        ],
        "plan": [
            ("Friday 12",   "Coronation chickpea wraps",      "Mango and black bean tacos",    "Session A: make double batch of coronation filling"),
            ("Saturday 13", "Tabbouleh with pitta and hummus","Lemon and feta orzo",           "Tabbouleh bulgur soaks cold — no cooking needed"),
            ("Sunday 14",   "Coronation chickpea wraps",      "Sweet potato & chickpea curry", "Session B: curry × 8 — eat 2, freeze 4"),
            ("Monday 15",   "Sweet potato curry + flatbread", "Tantanmen (noodle soup)",       "10 min reheat for lunch"),
            ("Tuesday 16",  "Orzo leftovers",                 "Salt and pepper tofu with rice",""),
            ("Wednesday 17","Greek white bean salad",         "Peri peri traybake",            "Make enough traybake for Thu lunch too"),
            ("Thursday 18", "Peri peri traybake leftovers",   "Creamy Cajun pasta",            ""),
        ],
        "schedule": [
            ("Session A","Friday (10 min)",  "Coronation chickpea filling","Double batch","10 min","Fri + Sun lunch","No","Lasts 2 days in fridge. Make fresh midweek if wanted."),
            ("Session B","Sunday (~40 min)", "Sweet potato & chickpea curry","8","~40 min","Sun dinner + Mon lunch","4 portions","Serve with rice cooked separately"),
        ],
        "ingredients": [
            ("Tinned black beans",   "2 tins",       "Mango and black bean tacos","Tins / dry"),
            ("Tinned chickpeas",     "4 tins",       "Coronation filling × 2 batches (2 tins each)","Tins / dry"),
            ("Tinned butter beans",  "2 tins",       "Lemon orzo (1 tin), Greek white bean salad (1 tin)","Tins / dry"),
            ("Fine bulgur wheat",    "75g",          "Tabbouleh — soaks in cold water, no cooking","Tins / dry"),
            ("Orzo",                 "300g",         "Lemon and feta orzo","Tins / dry"),
            ("Noodles (ramen / egg)","2 nests",      "Tantanmen","Tins / dry"),
            ("Pasta",                "300g",         "Creamy Cajun pasta","Tins / dry"),
            ("Rice",                 "In stock",     "Sweet potato curry, salt & pepper tofu","Tins / dry"),
            ("Tinned tomatoes",      "2 tins",       "Sweet potato curry","Tins / dry"),
            ("Tinned coconut milk",  "1 tin",        "Sweet potato curry","Tins / dry"),
            ("Tortilla wraps",       "8",            "Coronation chickpea wraps","Tins / dry"),
            ("Small corn tortillas", "8",            "Mango tacos","Tins / dry"),
            ("Pitta breads",         "4",            "With tabbouleh (Sat lunch)","Tins / dry"),
            ("Vegetable stock",      "1 litre",      "Tantanmen, Cajun pasta","Tins / dry"),
            ("Mango",                "2",            "Taco salsa (1), leftover alongside tabbouleh (1)","Produce"),
            ("Red peppers",          "5",            "Peri peri traybake (3–4), taco salsa (1)","Produce"),
            ("Courgette",            "2",            "Peri peri traybake","Produce"),
            ("Sweet potatoes",       "3 large",      "Sweet potato & chickpea curry","Produce"),
            ("Spinach",              "1 bag",        "Lemon orzo, salt & pepper tofu (greens)","Produce"),
            ("Cherry tomatoes",      "1 punnet",     "Greek white bean salad, tabbouleh","Produce"),
            ("Ripe tomatoes",        "4",            "Tabbouleh (need 4 finely diced)","Produce"),
            ("Cucumber",             "2",            "Tabbouleh (1), Greek white bean salad (½)","Produce"),
            ("Red onion",            "3",            "Peri peri traybake, taco salsa, Greek salad","Produce"),
            ("Spring onions",        "1 bunch",      "Salt & pepper tofu, coronation wraps","Produce"),
            ("Garlic",               "1 bulb",       "Sweet potato curry, tantanmen, peri peri","Produce"),
            ("Fresh ginger",         "Thumb-sized",  "Sweet potato curry, tantanmen","Produce"),
            ("Limes",                "3",            "Mango tacos (2), coronation wraps (1)","Produce"),
            ("Lemons",               "2",            "Lemon orzo, tabbouleh","Produce"),
            ("Flat-leaf parsley",    "3 large bunches","Tabbouleh — needs much more than you'd expect","Produce"),
            ("Fresh mint",           "1 bunch",      "Tabbouleh, Greek white bean salad","Produce"),
            ("Avocado",              "2",            "Mango tacos","Produce"),
            ("Cos / Little Gem lettuce","1",         "Coronation chickpea wraps","Produce"),
            ("Firm tofu",            "2 blocks",     "Tantanmen, salt & pepper tofu","Dairy / fridge"),
            ("Tofu or Quorn pieces", "1 pack",       "Peri peri traybake","Dairy / fridge"),
            ("Feta",                 "1 block (200g)","Lemon orzo + Greek white bean salad","Dairy / fridge"),
            ("Soured cream or yoghurt","1 pot",      "Mango tacos","Dairy / fridge"),
            ("Cream or cream cheese","150ml / 150g", "Creamy Cajun pasta","Dairy / fridge"),
            ("Mild curry powder",    "In stock",     "Coronation filling","Spices / pantry"),
            ("Mango chutney",        "1 jar",        "Coronation filling","Spices / pantry"),
            ("Cajun spice blend",    "In stock",     "Creamy Cajun pasta, peri peri traybake","Spices / pantry"),
            ("Smoked paprika",       "In stock",     "Mango tacos, peri peri","Spices / pantry"),
            ("Ground cumin",         "In stock",     "Mango tacos, sweet potato curry","Spices / pantry"),
            ("Garam masala",         "In stock",     "Sweet potato curry, coronation filling","Spices / pantry"),
            ("Turmeric",             "In stock",     "Coronation filling, sweet potato curry","Spices / pantry"),
            ("Sesame oil",           "In stock",     "Tantanmen, salt & pepper tofu","Spices / pantry"),
            ("Soy sauce",            "In stock",     "Tantanmen, salt & pepper tofu, peri peri","Spices / pantry"),
            ("Miso paste",           "In stock",     "Tantanmen broth","Spices / pantry"),
            ("Kalamata olives",      "1 jar",        "Greek white bean salad","Spices / pantry"),
            ("Red wine vinegar",     "In stock",     "Greek white bean salad, tabbouleh","Spices / pantry"),
            ("Raisins or sultanas",  "Small bag",    "Coronation filling","Spices / pantry"),
            ("Flaked almonds",       "Small bag",    "Coronation filling (optional)","Spices / pantry"),
            ("Peri peri sauce",      "1 bottle",     "Peri peri traybake","Spices / pantry"),
            ("Frozen peas",          "In stock",     "Lemon orzo","Spices / pantry"),
        ],
    },
]

# ═══════════════════════════════════════════════════════════════════════════════
# GOOGLE SHEETS API HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

def hex_to_rgb(hex_str):
    h = hex_str.lstrip("#")
    return {
        "red":   int(h[0:2], 16) / 255,
        "green": int(h[2:4], 16) / 255,
        "blue":  int(h[4:6], 16) / 255,
    }

_BORDER_SIDE = {
    "style": "SOLID",
    "colorStyle": {"rgbColor": hex_to_rgb("BDBDBD")},
}
_ALL_BORDERS = {k: _BORDER_SIDE for k in ("top", "bottom", "left", "right")}

def cell_fmt(bg=None, bold=False, size=10, fg=None, h_align="LEFT",
             v_align="MIDDLE", wrap=False, link=None, underline=False):
    """Return a userEnteredFormat dict for the Sheets API."""
    fmt = {
        "textFormat": {
            "fontFamily": "Arial",
            "fontSize": size,
            "bold": bold,
            "foregroundColor": hex_to_rgb(fg or DARK_GREY),
            "underline": underline,
        },
        "horizontalAlignment": h_align,
        "verticalAlignment":   v_align,
        "wrapStrategy":        "WRAP" if wrap else "OVERFLOW_CELL",
        "borders":             _ALL_BORDERS,
    }
    if bg:
        fmt["backgroundColor"] = hex_to_rgb(bg)
    if link:
        fmt["textFormat"]["link"] = {"uri": link}
    return fmt


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET WRITER  — accumulates data and formatting, then emits batch requests
# ═══════════════════════════════════════════════════════════════════════════════

class SheetWriter:
    """Collects cell writes, merges, and dimension changes for one sheet."""

    # openpyxl uses points for row height; Sheets uses pixels.  1pt ≈ 1.33px.
    # openpyxl column widths are in "characters"; 1 char ≈ 7.5px.
    _PT_TO_PX  = 1.33
    _CHAR_TO_PX = 7.5

    def __init__(self, sheet_id):
        self.sheet_id    = sheet_id
        self._cells      = {}   # (row0, col0) -> {"value", "fmt"}
        self._merges     = []   # list of GridRange dicts
        self._row_px     = {}   # row0 -> pixels
        self._col_px     = {}   # col0 -> pixels
        self.frozen_rows = 0
        self._max_row    = 0
        self._max_col    = 0

    # ── write helpers ──────────────────────────────────────────────────────────

    def write(self, row1, col1, value=None, fmt=None):
        """Write a single cell.  row1 / col1 are 1-indexed."""
        key = (row1 - 1, col1 - 1)
        self._cells[key] = {"value": value, "fmt": fmt}
        self._max_row = max(self._max_row, row1)
        self._max_col = max(self._max_col, col1)

    def merge(self, r1, c1, r2, c2):
        """Merge from (r1,c1) to (r2,c2) inclusive, all 1-indexed."""
        self._merges.append({
            "sheetId":          self.sheet_id,
            "startRowIndex":    r1 - 1,
            "endRowIndex":      r2,
            "startColumnIndex": c1 - 1,
            "endColumnIndex":   c2,
        })

    def row_height(self, row1, pts):
        self._row_px[row1 - 1] = max(1, int(pts * self._PT_TO_PX))

    def col_width(self, col_letter, chars):
        idx = ord(col_letter.upper()) - ord("A")
        self._col_px[idx] = max(1, int(chars * self._CHAR_TO_PX))

    # ── request generation ─────────────────────────────────────────────────────

    def requests(self):
        reqs = []

        # 1. Cell values + formats
        if self._cells:
            rows_data = []
            for r in range(self._max_row):
                row_values = []
                for c in range(self._max_col):
                    cell = self._cells.get((r, c), {})
                    cd   = {}
                    val  = cell.get("value")
                    if val is not None:
                        if isinstance(val, bool):
                            cd["userEnteredValue"] = {"boolValue": val}
                        elif isinstance(val, (int, float)):
                            cd["userEnteredValue"] = {"numberValue": val}
                        else:
                            cd["userEnteredValue"] = {"stringValue": str(val)}
                    if cell.get("fmt"):
                        cd["userEnteredFormat"] = cell["fmt"]
                    row_values.append(cd)
                rows_data.append({"values": row_values})

            reqs.append({
                "updateCells": {
                    "range": {
                        "sheetId":          self.sheet_id,
                        "startRowIndex":    0,
                        "startColumnIndex": 0,
                    },
                    "rows":   rows_data,
                    "fields": "userEnteredValue,userEnteredFormat",
                }
            })

        # 2. Merges
        for gr in self._merges:
            reqs.append({"mergeCells": {"range": gr, "mergeType": "MERGE_ALL"}})

        # 3. Row heights
        for row0, px in self._row_px.items():
            reqs.append({
                "updateDimensionProperties": {
                    "range": {
                        "sheetId":    self.sheet_id,
                        "dimension":  "ROWS",
                        "startIndex": row0,
                        "endIndex":   row0 + 1,
                    },
                    "properties": {"pixelSize": px},
                    "fields":     "pixelSize",
                }
            })

        # 4. Column widths
        for col0, px in self._col_px.items():
            reqs.append({
                "updateDimensionProperties": {
                    "range": {
                        "sheetId":    self.sheet_id,
                        "dimension":  "COLUMNS",
                        "startIndex": col0,
                        "endIndex":   col0 + 1,
                    },
                    "properties": {"pixelSize": px},
                    "fields":     "pixelSize",
                }
            })

        # 5. Freeze rows
        if self.frozen_rows:
            reqs.append({
                "updateSheetProperties": {
                    "properties": {
                        "sheetId":        self.sheet_id,
                        "gridProperties": {"frozenRowCount": self.frozen_rows},
                    },
                    "fields": "gridProperties.frozenRowCount",
                }
            })

        return reqs


# ═══════════════════════════════════════════════════════════════════════════════
# SHARED LAYOUT HELPERS  (mirror the openpyxl helpers in the original script)
# ═══════════════════════════════════════════════════════════════════════════════

NUM_COLS = 8   # all sheets use 8 columns

def _title_row(sw, row, text, bg, fg=WHITE, size=13, height=28):
    fmt = cell_fmt(bg=bg, bold=True, size=size, fg=fg, h_align="LEFT", wrap=False)
    sw.write(row, 1, text, fmt)
    for c in range(2, NUM_COLS + 1):
        sw.write(row, c, None, cell_fmt(bg=bg))
    sw.merge(row, 1, row, NUM_COLS)
    sw.row_height(row, height)

def _section_header(sw, row, text, fg, bg, height=20):
    fmt = cell_fmt(bg=bg, bold=True, size=10, fg=fg, h_align="LEFT", wrap=False)
    sw.write(row, 1, text, fmt)
    for c in range(2, NUM_COLS + 1):
        sw.write(row, c, None, cell_fmt(bg=bg))
    sw.merge(row, 1, row, NUM_COLS)
    sw.row_height(row, height)

def _col_headers(sw, row, headers, fg, bg, height=18):
    for col, hdr in enumerate(headers, 1):
        sw.write(row, col, hdr,
                 cell_fmt(bg=bg, bold=True, size=10, fg=fg, h_align="CENTER"))
    sw.row_height(row, height)

def _gap_row(sw, row, height=8):
    sw.row_height(row, height)

def _data_row(sw, row, values, row_colour, link_cols=None, height=20):
    wrap_cols = {1, 7, 8}
    for col, val in enumerate(values, 1):
        is_link = link_cols and col in link_cols and val and str(val).startswith("http")
        fmt = cell_fmt(
            bg=row_colour,
            fg=LINK_BLUE if is_link else DARK_GREY,
            h_align="LEFT" if col in wrap_cols else "CENTER",
            wrap=(col in wrap_cols),
            underline=is_link,
            link=val if is_link else None,
        )
        sw.write(row, col, val if not is_link else "link", fmt)
    sw.row_height(row, height)


# ═══════════════════════════════════════════════════════════════════════════════
# RECIPE EXTRACTION FROM SOURCE FILE  (identical logic to original)
# ═══════════════════════════════════════════════════════════════════════════════

def extract_recipes(source_path):
    src        = load_workbook(source_path)
    seen_keys  = set()
    tab_recipes = {}
    skip_values = ("", "recipe name", "lunch ideas", "none")

    for tab_name, _, _ in CUISINE_TABS:
        if tab_name not in src.sheetnames:
            continue
        ws        = src[tab_name]
        is_baking = (tab_name == "Baking")
        is_lunch  = (tab_name == "Lunch Ideas")
        recipes   = []

        for row in ws.iter_rows(min_row=2, max_row=300, min_col=1, max_col=5, values_only=True):
            name = row[0]
            if not name or str(name).strip().lower() in skip_values:
                continue
            name = str(name).strip()
            key  = re.sub(r"\s+", " ", name.lower())
            if key in seen_keys:
                continue
            seen_keys.add(key)

            def clean(val):
                v = str(val).strip() if val else ""
                return "" if v in ("None", "") else v

            if is_baking:
                cuisine, link, notes = "Baking", clean(row[1]), clean(row[2])
            elif is_lunch:
                cuisine, link, notes = "Lunch", "", ""
            else:
                cuisine, link, notes = clean(row[1]), clean(row[2]), clean(row[3])
                if notes and re.match(r"^\d{4}-\d{2}-\d{2}", notes):
                    notes = ""

            recipes.append({"name": name, "cuisine": cuisine, "link": link, "notes": notes})

        tab_recipes[tab_name] = recipes

    return tab_recipes


# ═══════════════════════════════════════════════════════════════════════════════
# BUILD RECIPE LIST SHEET
# ═══════════════════════════════════════════════════════════════════════════════

CATEGORY_FILLS = {
    "Favourite":       (LIGHT_GREEN,  PALE_GREEN),
    "Old Favourite":   (LIGHT_BLUE,   PALE_BLUE),
    "Popular":         (LIGHT_AMBER,  PALE_AMBER),
    "Out of Rotation": ("E8D5FF",     "F5EEFF"),
    "":                (LIGHT_GREY,   WHITE),
}

def build_recipe_list(sw, tab_recipes):
    r = 1

    _title_row(sw, r, "Master recipe list", DARK_GREEN, height=28)
    r += 1
    _gap_row(sw, r); r += 1

    headers = ["Recipe","Cuisine","Category","Source","Prep (mins)",
               "Main protein","Batch cook?","Notes / changes"]
    _col_headers(sw, r, headers, DARK_GREEN, LIGHT_GREEN); r += 1

    for tab_name, tab_label, tab_colour in CUISINE_TABS:
        if tab_name not in tab_recipes or not tab_recipes[tab_name]:
            continue

        # Section divider
        for c in range(1, NUM_COLS + 1):
            sw.write(r, c, None, cell_fmt(bg=tab_colour))
        sw.write(r, 1, tab_label,
                 cell_fmt(bg=tab_colour, bold=True, fg=WHITE, h_align="LEFT", wrap=False))
        sw.merge(r, 1, r, NUM_COLS)
        sw.row_height(r, 18)
        r += 1

        for i, rec in enumerate(tab_recipes[tab_name]):
            cat = get_category(rec["name"])
            hc, bc = CATEGORY_FILLS.get(cat, CATEGORY_FILLS[""])
            row_colour = hc if i % 2 == 0 else bc

            name_sc    = sentence_case(rec["name"])
            cuisine_sc = sentence_case(rec["cuisine"]) if rec["cuisine"] not in ("Baking","Lunch") else rec["cuisine"]
            notes_sc   = sentence_case(rec["notes"])
            prep       = PREP_TIMES.get(r)

            vals = [name_sc, cuisine_sc, cat, tab_label, prep, None, None, notes_sc]
            for col, val in enumerate(vals, 1):
                wrap = col in {1, 8}
                sw.write(row=r, col1=col, value=val,
                         fmt=cell_fmt(bg=row_colour, h_align="LEFT" if wrap else "CENTER", wrap=wrap))
            sw.row_height(r, 18)
            r += 1

    # Legend
    legend_r = r + 2
    sw.write(legend_r, 1, "Category key",
             cell_fmt(bold=True, h_align="LEFT"))
    sw.merge(legend_r, 1, legend_r, 2)

    legend_entries = [
        ("Favourite",        LIGHT_GREEN, "Made regularly and recently"),
        ("Old favourite",    LIGHT_BLUE,  "Used to make often — worth revisiting"),
        ("Popular",          LIGHT_AMBER, "Made a handful of times, still in rotation"),
        ("Out of rotation",  "E8D5FF",    "Haven't made in a while"),
        ("(blank)",          LIGHT_GREY,  "Not yet tried, or not tracked in meal plans"),
    ]
    for j, (lbl, colour, desc) in enumerate(legend_entries):
        lr = legend_r + 1 + j
        sw.write(lr, 1, lbl, cell_fmt(bg=colour, bold=True, h_align="LEFT"))
        sw.write(lr, 2, desc, cell_fmt(h_align="LEFT"))
        sw.merge(lr, 2, lr, 4)

    # Column widths (A–I in original; we use 8 cols here)
    for letter, chars in zip("ABCDEFGH", [32,16,16,22,12,16,13,40]):
        sw.col_width(letter, chars)

    sw.frozen_rows = 3


# ═══════════════════════════════════════════════════════════════════════════════
# BUILD WEEKLY PLAN SHEET
# ═══════════════════════════════════════════════════════════════════════════════

def build_weekly_sheet(sw, week_data):
    alt   = [PALE_GREEN, WHITE]
    alt_a = [LIGHT_AMBER, PALE_AMBER]
    alt_t = [LIGHT_TEAL,  PALE_TEAL]
    r = 1

    # Title
    _title_row(sw, r, f"{week_data['title']} — Meal planner", DARK_GREEN)
    r += 1; _gap_row(sw, r); r += 1

    # Mains
    _section_header(sw, r, "MAINS", WHITE, MID_GREEN); r += 1
    _col_headers(sw, r,
        ["Recipe","Cuisine","Prep (mins)","Portions","Batch cook?","Main protein","Link","Notes"],
        DARK_GREEN, LIGHT_GREEN); r += 1
    for i, row_data in enumerate(week_data["mains"]):
        _data_row(sw, r, row_data, alt[i % 2], link_cols={7}); r += 1
    _gap_row(sw, r); r += 1

    # Lunches
    _section_header(sw, r, "LUNCHES & QUICK MEALS", WHITE, DARK_BLUE); r += 1
    _col_headers(sw, r,
        ["Option","","Prep (mins)","","Batch cook?","","","Notes"],
        DARK_BLUE, LIGHT_BLUE); r += 1
    for i, row_data in enumerate(week_data["lunches"]):
        _data_row(sw, r, row_data, alt[i % 2]); r += 1
    _gap_row(sw, r); r += 1

    # Week plan
    _section_header(sw, r, "WEEK PLAN", WHITE, AMBER); r += 1

    ph = r
    header_items = [("A",1,"Day"),("B",2,"Lunch"),("D",4,"Dinner"),("F",6,"Batch cook / prep notes")]
    for _, col, lbl in header_items:
        sw.write(ph, col, lbl,
                 cell_fmt(bg=LIGHT_AMBER, bold=True, fg=AMBER, h_align="CENTER"))
    for c in range(1, NUM_COLS + 1):
        if c not in {1, 2, 4, 6}:
            sw.write(ph, c, None, cell_fmt(bg=LIGHT_AMBER))
    sw.merge(ph, 2, ph, 3)
    sw.merge(ph, 4, ph, 5)
    sw.merge(ph, 6, ph, 8)
    sw.row_height(ph, 18); r += 1

    for i, (day, lunch, dinner, notes) in enumerate(week_data["plan"]):
        rc = PALE_AMBER if i % 2 == 0 else WHITE
        sw.write(r, 1, day,    cell_fmt(bg=rc, bold=True,  h_align="LEFT", wrap=True))
        sw.write(r, 2, lunch,  cell_fmt(bg=rc, h_align="LEFT", wrap=True))
        sw.write(r, 4, dinner, cell_fmt(bg=rc, h_align="LEFT", wrap=True))
        sw.write(r, 6, notes,  cell_fmt(bg=rc, h_align="LEFT", wrap=True))
        for c in [3, 5, 7, 8]:
            sw.write(r, c, None, cell_fmt(bg=rc))
        sw.merge(r, 2, r, 3)
        sw.merge(r, 4, r, 5)
        sw.merge(r, 6, r, 8)
        sw.row_height(r, 20); r += 1
    _gap_row(sw, r); r += 1

    # Cooking schedule
    _section_header(sw, r, "COOKING SCHEDULE", WHITE, TEAL); r += 1
    _col_headers(sw, r,
        ["Session","Day / time","What to make","Portions","Active time","Eat","Freeze","Notes"],
        TEAL, LIGHT_TEAL); r += 1
    for i, row_data in enumerate(week_data.get("schedule", [])):
        rc = alt_a[i % 2]
        for col, val in enumerate(row_data, 1):
            wrap = col in {3, 8}
            sw.write(r, col, val,
                     cell_fmt(bg=rc, bold=(col == 1),
                               h_align="LEFT" if wrap else "CENTER", wrap=wrap))
        sw.row_height(r, 22); r += 1
    _gap_row(sw, r); r += 1

    # Ingredient list
    _section_header(sw, r, "INGREDIENT LIST", WHITE, TEAL); r += 1
    _col_headers(sw, r,
        ["Item","Quantity","Used in","Category","","","",""],
        TEAL, LIGHT_TEAL); r += 1
    for i, (item, qty, used_in, cat) in enumerate(week_data.get("ingredients", [])):
        rc = alt_t[i % 2]
        for col, (val, wrap) in enumerate(
                [(item,True),(qty,False),(used_in,True),(cat,False)], 1):
            sw.write(r, col, val,
                     cell_fmt(bg=rc, bold=(col == 1),
                               h_align="LEFT" if wrap else "CENTER", wrap=wrap))
        for c in range(5, 9):
            sw.write(r, c, None, cell_fmt(bg=rc))
        sw.row_height(r, 18); r += 1

    # Column widths
    for letter, chars in zip("ABCDEFGH", [32,14,12,10,18,18,24,36]):
        sw.col_width(letter, chars)

    sw.frozen_rows = 2


# ═══════════════════════════════════════════════════════════════════════════════
# GOOGLE SHEETS: AUTH, CREATE/CLEAR SHEETS, PUSH REQUESTS
# ═══════════════════════════════════════════════════════════════════════════════

def get_service():
    creds = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
    return build("sheets", "v4", credentials=creds)

def get_or_create_sheet(service, spreadsheet_id, title, index=0):
    """Return the sheetId for a sheet with the given title, creating it if needed."""
    meta = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    for sheet in meta["sheets"]:
        if sheet["properties"]["title"] == title:
            return sheet["properties"]["sheetId"]

    resp = service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": [{"addSheet": {"properties": {"title": title, "index": index}}}]},
    ).execute()
    return resp["replies"][0]["addSheet"]["properties"]["sheetId"]

def clear_sheet(service, spreadsheet_id, sheet_id):
    """Delete all content and formatting from a sheet."""
    service.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": [
            {"updateCells": {
                "range": {"sheetId": sheet_id},
                "fields": "userEnteredValue,userEnteredFormat",
            }},
            {"unmergeCells": {"range": {"sheetId": sheet_id}}},
        ]},
    ).execute()

def push_sheet(service, spreadsheet_id, sheet_id, sw):
    """Send all accumulated requests for one SheetWriter to the API."""
    reqs = sw.requests()
    if not reqs:
        return
    # Sheets API has a limit of ~2 MB per request body; split into chunks.
    CHUNK = 200
    for i in range(0, len(reqs), CHUNK):
        service.spreadsheets().batchUpdate(
            spreadsheetId=spreadsheet_id,
            body={"requests": reqs[i:i + CHUNK]},
        ).execute()


# ═══════════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    if SPREADSHEET_ID == "YOUR_SPREADSHEET_ID_HERE":
        raise SystemExit(
            "Please set SPREADSHEET_ID in the script before running.\n"
            "Find it in your Google Sheets URL: "
            "https://docs.google.com/spreadsheets/d/<ID>/edit"
        )

    print("Authenticating...")
    service = get_service()

    # ── Recipe List sheet ──────────────────────────────────────────────────────
    if os.path.exists(SOURCE_FILE):
        print(f"Loading recipes from {SOURCE_FILE}...")
        tab_recipes = extract_recipes(SOURCE_FILE)
        total = sum(len(v) for v in tab_recipes.values())
        print(f"  {total} recipes across {len(tab_recipes)} tabs")

        sheet_id = get_or_create_sheet(service, SPREADSHEET_ID, "Recipe List")
        clear_sheet(service, SPREADSHEET_ID, sheet_id)
        sw = SheetWriter(sheet_id)
        build_recipe_list(sw, tab_recipes)
        push_sheet(service, SPREADSHEET_ID, sheet_id, sw)
        print("  Wrote: Recipe List")
    else:
        print(f"  Skipping Recipe List ({SOURCE_FILE} not found)")

    # ── Weekly plan sheets ─────────────────────────────────────────────────────
    for idx, plan in enumerate(WEEKLY_PLANS):
        title = plan["sheet_name"]
        print(f"Building sheet: {title}")
        sheet_id = get_or_create_sheet(service, SPREADSHEET_ID, title, index=idx)
        clear_sheet(service, SPREADSHEET_ID, sheet_id)
        sw = SheetWriter(sheet_id)
        build_weekly_sheet(sw, plan)
        push_sheet(service, SPREADSHEET_ID, sheet_id, sw)
        print(f"  Wrote: {title}")

    print("\nDone. Open your spreadsheet to see the result.")

if __name__ == "__main__":
    main()
