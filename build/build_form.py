"""Builds the KoboToolbox XLSForm for the Private Tree Registration app."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from data import PROVINCES, DISTRICTS, SPECIES
from consent import CONSENT_EN, CONSENT_NE

OUT = sys.argv[1] if len(sys.argv) > 1 else "Tree_Registration_XLSForm.xlsx"
EN, NE = "English (en)", "Nepali (ne)"

COLS = ["type", "name", f"label::{EN}", f"label::{NE}", f"hint::{EN}", f"hint::{NE}",
        "required", f"required_message::{EN}", f"required_message::{NE}",
        "relevant", "constraint", f"constraint_message::{EN}", f"constraint_message::{NE}",
        "calculation", "default", "appearance", "choice_filter", "parameters",
        "read_only", "body::accept"]

rows = []
REQ_EN, REQ_NE = "This field is required.", "यो विवरण अनिवार्य छ।"


def q(type_, name, en="", ne="", **kw):
    r = {"type": type_, "name": name, f"label::{EN}": en, f"label::{NE}": ne}
    if kw.pop("req", False):
        r.update({"required": "yes", f"required_message::{EN}": REQ_EN, f"required_message::{NE}": REQ_NE})
    hint = kw.pop("hint", None)
    if hint:
        r[f"hint::{EN}"], r[f"hint::{NE}"] = hint
    cmsg = kw.pop("cmsg", None)
    if cmsg:
        r[f"constraint_message::{EN}"], r[f"constraint_message::{NE}"] = cmsg
    for k, v in kw.items():
        r[{"accept": "body::accept"}.get(k, k)] = v
    rows.append(r)


def calc(name, expr):
    q("calculate", name, calculation=expr)


EMAIL_RX = "regex(., '^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}$')"
EMAIL_MSG = ("Enter a valid e-mail address.", "सही इमेल ठेगाना लेख्नुहोस्।")
GPS_PARAMS = "capture-accuracy=5 warning-accuracy=10"

# ---------- metadata ----------
for t in ["start", "end", "today", "deviceid", "username"]:
    q(t, t)

# ---------- 1. Login ----------
q("begin_group", "login", "Login", "लगइन", appearance="field-list")
q("note", "lang_note",
  "**Welcome to Private Tree Registration.** To change language, open the menu (⋮) and choose *Change language* → Nepali. On the web form use the language box at the top.",
  "**निजी रूख दर्तामा स्वागत छ।** भाषा बदल्न मेनु (⋮) खोलेर *Change language* मा English/Nepali छान्नुहोस्। वेब फारममा माथिको भाषा बाकस प्रयोग गर्नुहोस्।")
q("text", "user_phone", "Mobile number (login ID)", "मोबाइल नम्बर (लगइन आईडी)", req=True,
  appearance="numbers", constraint="regex(., '^9[678][0-9]{8}$')",
  cmsg=("Enter a 10-digit Nepali mobile number starting with 96, 97 or 98.",
        "९६, ९७ वा ९८ बाट सुरु हुने १० अङ्कको मोबाइल नम्बर लेख्नुहोस्।"),
  hint=("Your mobile number identifies all your submissions.", "तपाईंका सबै दर्ता यही मोबाइल नम्बरबाट चिनिन्छन्।"))
q("text", "user_phone_confirm", "Re-enter mobile number", "मोबाइल नम्बर फेरि लेख्नुहोस्", req=True,
  appearance="numbers", constraint=". = ${user_phone}",
  cmsg=("Numbers do not match.", "नम्बर मिलेन।"))
q("text", "user_name", "Your full name (person filling this form)", "तपाईंको पूरा नाम (फारम भर्ने व्यक्ति)", req=True)
q("text", "user_email", "Your e-mail address", "तपाईंको इमेल ठेगाना", req=True,
  constraint=EMAIL_RX, cmsg=EMAIL_MSG,
  hint=("The dataset and documents are sent here by default.", "तथ्याङ्क र कागजात पूर्वनिर्धारित रूपमा यही इमेलमा पठाइन्छ।"))
q("select_one role", "user_role", "You are", "तपाईं", req=True)
q("select_one lang", "pref_lang", "Language for the e-mailed report", "इमेल प्रतिवेदनको भाषा", req=True, default="en")
q("end_group", "")

# ---------- 2. Owner details ----------
q("begin_group", "owner", "Private forest owner details", "निजी वनधनीको विवरण")
q("text", "owner_name", "Name of private forest owner", "निजी वनधनीको नाम", req=True)
q("text", "owner_phone", "Owner's phone number (if different)", "वनधनीको फोन नम्बर (फरक भएमा)",
  appearance="numbers", constraint="regex(., '^[0-9]{7,10}$')", cmsg=("Digits only.", "अङ्क मात्र लेख्नुहोस्।"))
q("select_one province", "province", "Province", "प्रदेश", req=True, appearance="minimal")
q("select_one district", "district", "District", "जिल्ला", req=True, appearance="minimal autocomplete",
  choice_filter="province=${province}")
q("text", "municipality", "Municipality / Rural municipality (in English)", "नगरपालिका / गाउँपालिका (अङ्ग्रेजीमा)", req=True,
  constraint="regex(normalize-space(.), '^[A-Za-z][A-Za-z .-]+$')",
  cmsg=("Write the name in English letters, e.g. Belbari.", "नाम अङ्ग्रेजी अक्षरमा लेख्नुहोस्, जस्तै Belbari."),
  hint=("Write the name only, without 'Municipality'. Tree IDs use its first letter.",
        "'नगरपालिका' नलेखी नाम मात्र लेख्नुहोस्। रूख आईडीमा यसको पहिलो अक्षर प्रयोग हुन्छ।"))
q("integer", "ward", "Ward number", "वडा नम्बर", req=True, constraint=". >= 1 and . <= 35",
  cmsg=("Ward must be 1–35.", "वडा १–३५ हुनुपर्छ।"))
q("text", "tole", "Tole / village", "टोल / गाउँ")
q("text", "citizenship_no", "Citizenship certificate number", "नागरिकता प्रमाणपत्र नम्बर", req=True)
q("text", "kitta_no", "Land parcel (kitta) number", "कित्ता नम्बर", req=True,
  hint=("If the plantation covers several parcels, separate them with commas.", "धेरै कित्ता भए अल्पविरामले छुट्याउनुहोस्।"))
q("text", "map_sheet_no", "Map sheet number (from lalpurja)", "नक्सा सिट नम्बर (लालपुर्जाबाट)")
q("decimal", "area_value", "Area of the land parcel", "जग्गाको क्षेत्रफल", req=True,
  constraint=". > 0", cmsg=("Area must be more than 0.", "क्षेत्रफल ० भन्दा बढी हुनुपर्छ।"))
q("select_one area_unit", "area_unit", "Area unit", "क्षेत्रफलको एकाइ", req=True, appearance="minimal")
calc("area_m2",
     "if(${area_unit}='ropani', ${area_value} * 508.72, if(${area_unit}='aana', ${area_value} * 31.80, "
     "if(${area_unit}='bigha', ${area_value} * 6772.63, if(${area_unit}='kattha', ${area_value} * 338.63, "
     "if(${area_unit}='dhur', ${area_value} * 16.93, if(${area_unit}='hectare', ${area_value} * 10000, "
     "if(${area_unit}='acre', ${area_value} * 4046.86, ${area_value})))))))")
calc("area_ha", "round(${area_m2} div 10000, 4)")
q("note", "area_note", "Area = **${area_ha} ha**", "क्षेत्रफल = **${area_ha} हेक्टर**", relevant="${area_value} > 0")
calc("id_prefix",
     "concat(substr(${district}, 0, 1), translate(substr(normalize-space(${municipality}), 0, 1), "
     "'abcdefghijklmnopqrstuvwxyz', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'))")
q("end_group", "")

# ---------- 3. Documents ----------
q("begin_group", "documents", "Documents", "कागजात")
q("image", "doc_citizenship", "Citizenship certificate (photo or scan)", "नागरिकता प्रमाणपत्र (फोटो वा स्क्यान)", req=True,
  hint=("Take a clear photo of both sides on one page, or choose from gallery.", "दुवै पाटो देखिने गरी स्पष्ट फोटो खिच्नुहोस् वा ग्यालरीबाट छान्नुहोस्।"))
q("image", "doc_citizenship_back", "Citizenship certificate – back side (optional)", "नागरिकता प्रमाणपत्र – पछाडिको पाटो (ऐच्छिक)")
q("image", "doc_lalpurja", "Land ownership certificate (lalpurja)", "जग्गाधनी प्रमाणपुर्जा (लालपुर्जा)", req=True)
q("file", "doc_other", "Other supporting document – PDF or image (optional)", "अन्य सहायक कागजात – PDF वा फोटो (ऐच्छिक)",
  accept="application/pdf,image/*",
  hint=("e.g. consent letter from the landowner, blueprint (naksa) of the parcel.", "जस्तै जग्गाधनीको मन्जुरीनामा, कित्ता नक्सा।"))
q("end_group", "")

# ---------- 4. Boundary ----------
q("begin_group", "boundary_grp", "Land parcel boundary", "जग्गाको सिमाना")
q("note", "bp_help",
  "Walk to each corner of the parcel in order (clockwise or anticlockwise). At each corner press **Start GPS** and wait until accuracy is 5 m or better. Then press **Add** to record the next point. Mark at least 3 points.",
  "जग्गाको प्रत्येक कुनामा क्रमैसँग (घडीको सुई घुम्ने वा उल्टो दिशामा) जानुहोस्। हरेक कुनामा **Start GPS** थिचेर शुद्धता ५ मिटर वा सोभन्दा राम्रो नआएसम्म पर्खनुहोस्। त्यसपछि अर्को बिन्दुका लागि **थप्नुहोस् (Add)** थिच्नुहोस्। कम्तीमा ३ बिन्दु अङ्कित गर्नुहोस्।")
q("begin_repeat", "boundary", "Boundary point", "सिमाना बिन्दु")
calc("bp_no", "position(..)")
q("geopoint", "bp_point", "Boundary point ${bp_no}", "सिमाना बिन्दु ${bp_no}", req=True, parameters=GPS_PARAMS)
calc("bp_lat", "selected-at(${bp_point}, 0)")
calc("bp_lon", "selected-at(${bp_point}, 1)")
calc("bp_xy", "concat(${bp_lon}, ' ', ${bp_lat})")
q("end_repeat", "")
calc("bp_count", "count(${boundary})")
calc("bp_first", "indexed-repeat(${bp_xy}, ${boundary}, 1)")
calc("boundary_points", "join(', ', ${bp_xy})")
calc("boundary_wkt", "concat('POLYGON((', ${boundary_points}, ', ', ${bp_first}, '))')")
q("acknowledge", "bp_ok", "Boundary marked with ${bp_count} points. Confirm to continue.",
  "${bp_count} बिन्दुले सिमाना अङ्कित भयो। अगाडि बढ्न पुष्टि गर्नुहोस्।", req=True,
  constraint="${bp_count} >= 3",
  cmsg=("Go back and mark at least 3 boundary points.", "पछाडि गएर कम्तीमा ३ सिमाना बिन्दु अङ्कित गर्नुहोस्।"))
q("end_group", "")

# ---------- 5. Trees ----------
q("begin_group", "trees_grp", "Tree details", "रूखको विवरण")
q("note", "tree_help",
  "Stand next to each tree inside the boundary and record it. Measure girth at breast height (1.3 m above ground). Press **Add** after each tree.",
  "सिमानाभित्रको प्रत्येक रूखको छेउमा उभिएर विवरण भर्नुहोस्। छाती उचाइ (जमिनबाट १.३ मिटर) मा गोलाइ नाप्नुहोस्। हरेक रूखपछि **थप्नुहोस् (Add)** थिच्नुहोस्।")
q("begin_repeat", "trees", "Tree", "रूख")
calc("tree_no", "position(..)")
calc("tree_id_temp", "concat(${id_prefix}, '-TMP', ${tree_no})")
q("note", "tree_id_note",
  "Tree no. **${tree_no}** – provisional ID **${tree_id_temp}**. The final ID (e.g. ${id_prefix}-0001) is assigned automatically on submission, numbered within the municipality.",
  "रूख नं. **${tree_no}** – अस्थायी आईडी **${tree_id_temp}**। पेस गरेपछि पालिकाभित्रको क्रमसङ्ख्यासहित अन्तिम आईडी (जस्तै ${id_prefix}-0001) स्वतः दिइन्छ।")
q("geopoint", "tree_point", "Tree location (GPS)", "रूखको स्थान (जीपीएस)", req=True, parameters=GPS_PARAMS)
q("select_one species", "species", "Species name", "प्रजातिको नाम", req=True, appearance="minimal autocomplete",
  hint=("Type to search. Choose 'Other' if the species is not listed.", "खोज्न टाइप गर्नुहोस्। सूचीमा नभए 'अन्य' छान्नुहोस्।"))
q("text", "species_other", "Write the species name (local and/or scientific)", "प्रजातिको नाम लेख्नुहोस् (स्थानीय र/वा वैज्ञानिक)",
  req=True, relevant="${species} = 'other'")
q("select_one size_type", "size_type", "Size measured as", "मोटाइ नापको प्रकार", req=True, default="girth", appearance="horizontal")
q("decimal", "size_value", "Tree size (girth or diameter at 1.3 m)", "रूखको मोटाइ (१.३ मिटरमा गोलाइ वा व्यास)", req=True,
  constraint=". > 0 and . < 2000", cmsg=("Enter a realistic size.", "वास्तविक मोटाइ लेख्नुहोस्।"))
q("select_one size_unit", "size_unit", "Size unit", "मोटाइको एकाइ", req=True, default="cm", appearance="horizontal")
q("decimal", "height_value", "Tree height", "रूखको उचाइ", req=True,
  constraint=". > 0 and . < 250", cmsg=("Enter a realistic height.", "वास्तविक उचाइ लेख्नुहोस्।"))
q("select_one height_unit", "height_unit", "Height unit", "उचाइको एकाइ", req=True, default="m", appearance="horizontal")
q("image", "tree_photo", "Tree photo (optional)", "रूखको फोटो (ऐच्छिक)")
calc("size_cm", "if(${size_unit} = 'inch', ${size_value} * 2.54, ${size_value})")
calc("dbh_cm", "round(if(${size_type} = 'girth', ${size_cm} div 3.14159265, ${size_cm}), 2)")
calc("height_m", "round(if(${height_unit} = 'ft', ${height_value} * 0.3048, ${height_value}), 2)")
calc("volume_m3", "round(0.5 * 0.785398 * (${dbh_cm} div 100) * (${dbh_cm} div 100) * ${height_m}, 4)")
calc("tree_lat", "selected-at(${tree_point}, 0)")
calc("tree_lon", "selected-at(${tree_point}, 1)")
calc("tree_boundary", "${boundary_points}")
q("note", "tree_summary",
  "DBH **${dbh_cm} cm**, height **${height_m} m**, estimated stem volume **${volume_m3} m³**.",
  "छाती उचाइको व्यास **${dbh_cm} से.मि.**, उचाइ **${height_m} मि.**, अनुमानित काण्ड आयतन **${volume_m3} घ.मि.**।",
  relevant="${height_value} > 0 and ${size_value} > 0")
q("end_repeat", "")
calc("tree_count", "count(${trees})")
calc("total_volume", "round(sum(${volume_m3}), 3)")
q("end_group", "")

# ---------- 6. Dataset ----------
q("begin_group", "dataset_grp", "Generate dataset", "तथ्याङ्क तयार गर्नुहोस्")
q("select_one yes_no", "generate_dataset", "All trees inside the boundary are recorded. Generate the dataset now?",
  "सिमानाभित्रका सबै रूख अभिलेख भए। अब तथ्याङ्क तयार गर्ने?", req=True,
  constraint=". = 'yes'", cmsg=("Go back and finish recording trees, then choose Yes.", "पछाडि गएर रूख अभिलेख पूरा गरी 'हो' छान्नुहोस्।"))
q("note", "dataset_summary",
  "**Dataset ready**\n\nOwner: ${owner_name}\n\nKitta: ${kitta_no}, ${municipality}-${ward}, ${district}\n\nBoundary points: ${bp_count}\n\nTrees: **${tree_count}**\n\nTotal estimated volume: **${total_volume} m³**\n\nColumns: Tree ID, species, size, DBH, height, volume, latitude, longitude, boundary points. A CSV table and a GeoJSON map file (boundary + trees) are created automatically when you submit.",
  "**तथ्याङ्क तयार भयो**\n\nवनधनी: ${owner_name}\n\nकित्ता: ${kitta_no}, ${municipality}-${ward}, ${district}\n\nसिमाना बिन्दु: ${bp_count}\n\nरूख सङ्ख्या: **${tree_count}**\n\nजम्मा अनुमानित आयतन: **${total_volume} घ.मि.**\n\nस्तम्भहरू: रूख आईडी, प्रजाति, मोटाइ, व्यास, उचाइ, आयतन, अक्षांश, देशान्तर, सिमाना बिन्दुहरू। पेस गर्दा CSV तालिका र GeoJSON नक्सा फाइल (सिमाना + रूख) स्वतः बन्छ।",
  relevant="${generate_dataset} = 'yes'")
q("end_group", "")

# ---------- 7. Consent & submit ----------
q("begin_group", "consent_grp", "Consent and submission", "सहमति र पेस")
q("note", "consent_text", CONSENT_EN, CONSENT_NE)
q("select_one agree", "consent", "Do you agree?", "के तपाईं सहमत हुनुहुन्छ?", req=True,
  hint=("You cannot submit without agreeing.", "सहमति नदिई पेस गर्न सकिँदैन।"))
q("select_one email_choice", "email_choice", "Where should the dataset and documents be e-mailed?",
  "तथ्याङ्क र कागजात कुन इमेलमा पठाउने?", req=True, relevant="${consent} = 'agree'", default="default")
q("text", "target_email", "Enter the e-mail address to receive the data", "तथ्याङ्क पाउने इमेल ठेगाना लेख्नुहोस्", req=True,
  relevant="${email_choice} = 'other'", constraint=EMAIL_RX, cmsg=EMAIL_MSG)
calc("final_email", "if(${email_choice} = 'other', ${target_email}, ${user_email})")
calc("consent_time", "if(${consent} = 'agree', once(format-date-time(now(), '%Y-%m-%d %H:%M:%S')), '')")
q("note", "submit_note",
  "Data will be stored in the official registry and e-mailed to **${final_email}**. Press **Save Form and Exit** (or **Submit** on the web), then **Send Finalized Form** when you have internet.",
  "तथ्याङ्क आधिकारिक दर्ता अभिलेखमा राखिन्छ र **${final_email}** मा पठाइन्छ। **Save Form and Exit** (वेबमा **Submit**) थिच्नुहोस्, इन्टरनेट भएपछि **Send Finalized Form** थिच्नुहोस्।",
  relevant="${consent} = 'agree'")
q("end_group", "")

# ---------- choices ----------
choices = []


def ch(list_name, name, en, ne, **extra):
    d = {"list_name": list_name, "name": name, f"label::{EN}": en, f"label::{NE}": ne}
    d.update(extra)
    choices.append(d)


ch("lang", "en", "English", "अङ्ग्रेजी")
ch("lang", "ne", "Nepali", "नेपाली")
ch("role", "owner", "Landowner", "जग्गाधनी")
ch("role", "family", "Family member of owner", "जग्गाधनीको परिवारको सदस्य")
ch("role", "forest_staff", "Forest office staff / enumerator", "वन कार्यालयका कर्मचारी / गणक")
ch("role", "other", "Other authorised person", "अन्य अधिकारप्राप्त व्यक्ति")
ch("yes_no", "yes", "Yes", "हो")
ch("yes_no", "no", "No", "होइन")
ch("agree", "agree", "I Agree", "म सहमत छु")
ch("email_choice", "default", "My e-mail given at login (${user_email})", "लगइनमा दिएको मेरो इमेल (${user_email})")
ch("email_choice", "other", "Another e-mail address", "अर्को इमेल ठेगाना")
for n, en, ne in PROVINCES:
    ch("province", n, en, ne)
for n, en, ne, p in DISTRICTS:
    ch("district", n, en, ne, province=p)
for n, en, ne in [("ropani", "Ropani", "रोपनी"), ("aana", "Aana", "आना"), ("bigha", "Bigha", "बिघा"),
                  ("kattha", "Kattha", "कट्ठा"), ("dhur", "Dhur", "धुर"), ("sqm", "Square metre", "वर्ग मिटर"),
                  ("hectare", "Hectare", "हेक्टर"), ("acre", "Acre", "एकड")]:
    ch("area_unit", n, en, ne)
for code, en, ne, sci in SPECIES:
    if code == "other":
        ch("species", code, en, ne)
    else:
        ch("species", code, f"{en} ({sci})", f"{ne} ({sci})")
ch("size_type", "girth", "Girth (circumference)", "गोलाइ (परिधि)")
ch("size_type", "diameter", "Diameter", "व्यास")
ch("size_unit", "cm", "cm", "से.मि.")
ch("size_unit", "inch", "inch", "इन्च")
ch("height_unit", "m", "metre", "मिटर")
ch("height_unit", "ft", "feet", "फिट")

# ---------- write workbook ----------
wb = Workbook()
hdr_font, hdr_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2E6B3F")


def write_sheet(ws, cols, data):
    ws.append(cols)
    for c in ws[1]:
        c.font, c.fill = hdr_font, hdr_fill
    for r in data:
        ws.append([r.get(c, "") for c in cols])
    for i, col in enumerate(cols, 1):
        letter = ws.cell(row=1, column=i).column_letter
        ws.column_dimensions[letter].width = 45 if col.startswith(("label", "hint", "calculation", "constraint")) else 18
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=False, vertical="top")
    ws.freeze_panes = "C2"


ws = wb.active
ws.title = "survey"
write_sheet(ws, COLS, rows)
ccols = ["list_name", "name", f"label::{EN}", f"label::{NE}", "province"]
write_sheet(wb.create_sheet("choices"), ccols, choices)
write_sheet(wb.create_sheet("settings"),
            ["form_title", "form_id", "version", "default_language", "instance_name", "style"],
            [{"form_title": "Private Tree Registration / निजी रूख दर्ता",
              "form_id": "private_tree_registration",
              "version": "2026120401",
              "default_language": EN,
              "instance_name": "concat(${district}, '-', ${municipality}, '-', ${kitta_no}, '-', ${owner_name})",
              "style": "pages"}])
wb.save(OUT)
print("rows:", len(rows), "choices:", len(choices), "->", OUT)
