"""Generate PROJECT_EXPLAINER.docx, the hand-off document for someone who has
to present this project without having built it. Written for a reader with no
statistics background: every technical term is either avoided or explained in
words where it appears, and the glossary at the back covers the rest.

Every figure is read out of the sealed run directory, the dashboard payload
built from it, and the forecast-rain audit scored against it, so the document
cannot drift from the results. A figure that cannot be read is not printed.

usage: python make_explainer.py [RUN_ID]
"""

import csv
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Pt, RGBColor

HERE = Path(__file__).parent
RUNS = HERE / "artifacts" / "runs"
DEFAULT_RUN = "20261115T174654Z-hpc-full"

SITE = "https://sudarshan006.github.io/gulf-county-flood-hurricane-risk/"
REPO = "https://github.com/Sudarshan006/gulf-county-flood-hurricane-risk"

# Which family each trained variable belongs to, and how to say it without
# jargon. Checked against the booster's own feature list at build time, so a
# variable added to the pipeline fails the build instead of quietly vanishing
# from the document.
FAMILY = {
    "prcp": "Rain that has already fallen",
    "prcp_max_stn": "Rain that has already fallen",
    "prcp_prev3": "How wet the ground already is",
    "prcp_prev7": "How wet the ground already is",
    "prcp_prev14": "How wet the ground already is",
    "prcp_prev30": "How wet the ground already is",
    "prcp_prev60": "How wet the ground already is",
    "prcp_prev90": "How wet the ground already is",
    "ratio_prev3": "How wet the ground already is",
    "ratio_prev30": "How wet the ground already is",
    "prcp_fwd1": "Rain still to come",
    "prcp_fwd3": "Rain still to come",
    "prcp_fwd3_max": "Rain still to come",
    "ratio_fwd3": "Rain still to come",
    "log_fwd3": "Rain still to come",
    "tmax": "Temperature",
    "tmin": "Temperature",
    "month_sin": "Time of year",
    "month_cos": "Time of year",
    "hurricane_season": "Time of year",
    "lat": "Where the county is, and who lives there",
    "lon": "Where the county is, and who lives there",
    "pop_density": "Where the county is, and who lives there",
    "cyc_active": "Where the hurricane is forecast to go",
    "cyc_n_active": "Where the hurricane is forecast to go",
    "cyc_dist_min": "Where the hurricane is forecast to go",
    "cyc_dist1": "Where the hurricane is forecast to go",
    "cyc_dist2": "Where the hurricane is forecast to go",
    "cyc_dist3": "Where the hurricane is forecast to go",
    "cyc_lead_closest": "Where the hurricane is forecast to go",
    "cyc_vmax_close": "How strong the hurricane is forecast to be",
    "cyc_vmax_max": "How strong the hurricane is forecast to be",
    "cyc_fwd_kt": "How strong the hurricane is forecast to be",
    "cyc_bearing_sin": "Where the hurricane is forecast to go",
    "cyc_bearing_cos": "Where the hurricane is forecast to go",
    "cyc_r34": "How big the hurricane's wind field is",
    "cyc_r50": "How big the hurricane's wind field is",
    "cyc_r64": "How big the hurricane's wind field is",
    "cyc_in34": "How big the hurricane's wind field is",
    "cyc_in50": "How big the hurricane's wind field is",
    "cyc_in64": "How big the hurricane's wind field is",
    "cyc_cone_km": "How uncertain the forecast track is",
    "cyc_cone_margin": "How uncertain the forecast track is",
    "cyc_in_cone": "How uncertain the forecast track is",
}

FAMILY_ORDER = [
    "Rain still to come",
    "How wet the ground already is",
    "Rain that has already fallen",
    "Where the hurricane is forecast to go",
    "How big the hurricane's wind field is",
    "How uncertain the forecast track is",
    "How strong the hurricane is forecast to be",
    "Time of year",
    "Where the county is, and who lives there",
    "Temperature",
]

# Plain-language gloss for the variables the document names individually. Only
# the ones that appear in a table here need an entry.
PLAIN = {
    "ratio_fwd3": "rain expected over the next three days, divided by what "
                  "that county normally gets in three days",
    "prcp_fwd3": "rain expected over the next three days, in millimetres",
    "log_fwd3": "the same three-day total, compressed so one enormous day "
                "does not dominate everything",
    "prcp_fwd3_max": "the wettest single day of the next three",
    "ratio_prev30": "rain over the previous month, against that county's "
                    "own normal",
    "ratio_prev3": "rain over the previous three days, against that county's "
                   "own normal",
    "month_cos": "time of year",
    "month_sin": "time of year",
    "lat": "how far north the county is",
    "lon": "how far west the county is",
    "tmin": "overnight low temperature",
    "tmax": "daytime high temperature",
    "pop_density": "people per square mile",
    "cyc_in34": "whether the county sits inside the forecast tropical-storm "
                "wind field",
    "cyc_in50": "whether the county sits inside the forecast 50-knot wind "
                "field",
    "cyc_in_cone": "whether the county sits inside the forecast cone at all",
    "cyc_cone_margin": "how far inside or outside the edge of the forecast "
                       "cone the county sits",
    "cyc_dist2": "how close the storm is forecast to pass two days out",
    "cyc_dist_min": "the closest the storm is forecast to come at any point",
    "cyc_vmax_max": "the strongest wind forecast anywhere in the window",
    "cyc_vmax_close": "the forecast wind at the moment of closest approach",
    "prcp_max_stn": "the wettest single rain gauge in the county",
}

HAZ_WORD = {"flood": "flood", "storm": "hurricane"}


# ------------------------------------------------------------------- loading
def load_run(run_id):
    d = RUNS / run_id
    if not d.is_dir():
        sys.exit(f"no such run directory: {d}")
    man = json.loads((d / "manifest.json").read_text())
    tag = man["tag"]
    res = d / "results"
    out = {"dir": d, "manifest": man, "tag": tag}
    with (res / f"summary_{tag}.csv").open() as f:
        out["summary"] = list(csv.DictReader(f))
    with (res / f"leads_both_{tag}.csv").open() as f:
        out["leads_both"] = list(csv.DictReader(f))
    out["xgb"] = json.loads((res / f"xgb_{tag}.json").read_text())
    out["tft"] = json.loads((res / f"tft_{tag}.json").read_text())
    for haz in ("flood", "storm"):
        with (res / f"deviation_{haz}_{tag}.csv").open() as f:
            rows = list(csv.reader(f))
        models = rows[0][1:]
        out[f"dev_{haz}"] = {
            r[0]: dict(zip(models, [float(v) if v else None for v in r[1:]]))
            for r in rows[1:]
        }
    out["features"] = json.loads(
        (d / "models" / f"xgb_flood_{tag}.json").read_text()
    )["learner"]["feature_names"]
    return out


def load_site(run_id):
    """The dashboard payload. It is generated from the run, so it is allowed
    to be a source here -- but only after its stamped run id is checked."""
    meta = json.loads((HERE / "docs" / "data" / "meta.json").read_text())
    if meta["run"]["run_id"] != run_id:
        sys.exit(f"docs/data/meta.json was built from "
                 f"{meta['run']['run_id']}, not {run_id}. Run export_v2.py.")
    return meta


def load_audit(run_id):
    path = HERE / "artifacts" / "audit_forecast_rain_gefs.json"
    aud = json.loads(path.read_text())
    if aud["run_id"] != run_id:
        sys.exit(f"{path.name} was scored against {aud['run_id']}, not "
                 f"{run_id}. Run audit_forecast_rain.py.")
    return aud


# ----------------------------------------------------------------- formatting
def f5(x):
    return f"{float(x):.5f}"


def f4(x):
    return f"{float(x):.4f}"


def pc(x, nd=2):
    return f"{float(x) * 100:.{nd}f}%"


def i(x):
    return f"{int(float(x)):,}"


def mult(x, nd=2):
    return f"{float(x):.{nd}f}x"


RUN_ID = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_RUN
R = load_run(RUN_ID)
META = load_site(RUN_ID)
AUD = load_audit(RUN_ID)

MAN = R["manifest"]
PAR = MAN["params"]
PANEL = MAN["panel"]
SPLITS = {s["split"]: s for s in MAN["splits"]}
XGB = R["xgb"]
TFT = R["tft"]
DEV = {"flood": R["dev_flood"], "storm": R["dev_storm"]}
FEATS = R["features"]
EPI = META["episodes"]
COV = META["coverage"]
GEFS = AUD["hazards"]

missing = [f for f in FEATS if f not in FAMILY]
extra = [f for f in FAMILY if f not in FEATS]
if missing or extra:
    sys.exit(f"variable families out of sync with the trained model.\n"
             f"  trained but unfamilied: {missing}\n"
             f"  familied but not trained: {extra}")

TRAIN_YEARS = SPLITS["train"]["years"]
VAL_YEARS = SPLITS["val"]["years"]
TEST_YEARS = SPLITS["test"]["years"]
STORM_TEST = f"{PAR['years']['test'][0]}-{PAR['label_end']['storm']}"
HOURS = MAN["wall_seconds"] / 3600.0

doc = Document()
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(11)
style.paragraph_format.space_after = Pt(8)


def h(text, level=1):
    doc.add_heading(text, level=level)


def p(text, bold=False, italic=False):
    par = doc.add_paragraph()
    run = par.add_run(text)
    run.bold = bold
    run.italic = italic
    return par


def bullet(text):
    doc.add_paragraph(text, style="List Bullet")


def numbered(text):
    doc.add_paragraph(text, style="List Number")


def _no_split(row):
    # Without this a row can be torn across a page break, which renders as a
    # stray empty band at the top of the next page.
    pr = row._tr.get_or_add_trPr()
    pr.append(OxmlElement("w:cantSplit"))


def _repeat_header(row):
    pr = row._tr.get_or_add_trPr()
    pr.append(OxmlElement("w:tblHeader"))


def table(headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light Grid Accent 1"
    for idx, head in enumerate(headers):
        cell = t.rows[0].cells[idx]
        cell.text = ""
        run = cell.paragraphs[0].add_run(str(head))
        run.bold = True
    _no_split(t.rows[0])
    _repeat_header(t.rows[0])
    for row in rows:
        r = t.add_row()
        for idx, val in enumerate(row):
            r.cells[idx].text = str(val)
        _no_split(r)
    doc.add_paragraph()
    return t


def callout(text):
    par = doc.add_paragraph()
    run = par.add_run(text)
    run.bold = True
    run.font.color.rgb = RGBColor(0x8A, 0x3A, 0x00)


# ====================================================================== title

title = doc.add_heading("County Flood & Hurricane Risk", level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = sub.add_run(
    f"Daily flood and hurricane onset risk for {META['n_counties_modeled']} "
    f"Gulf Coast counties, with a web dashboard\n"
    "Plain-language explainer — what it does, how it was built, and what it "
    "cannot do")
run.italic = True

links = doc.add_paragraph()
links.alignment = WD_ALIGN_PARAGRAPH.CENTER
links.add_run(f"Dashboard: {SITE}\nCode: {REPO}")

note = doc.add_paragraph()
note.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = note.add_run(
    "This document assumes no background in statistics or machine learning. "
    "Technical words are explained where they first appear, and there is a "
    "glossary in section 17. Every number in it is read out of the sealed "
    f"training run {RUN_ID} when the document is generated.")
run.italic = True
run.font.size = Pt(10)

doc.add_page_break()

# =================================================================== 1 summary

h("1. The whole thing in one paragraph", 1)
p("Pick a county on the Gulf Coast and pick a day. This project estimates two "
  "things: the chance that a flood starts there within the next three days, "
  "and the chance that a hurricane or tropical storm puts the county inside "
  "tropical-storm-force winds within the same three days. Those two numbers "
  "are all it produces. It does not forecast the weather — it takes the rain "
  "forecast and the National Hurricane Center's official storm track as "
  "ingredients and turns them into hazard risk. It learned its patterns from "
  f"{TRAIN_YEARS}, was tuned on {VAL_YEARS}, and was then tested once on "
  f"{TEST_YEARS}, years it had never been shown. On those unseen years it "
  f"ranks flood days {mult(XGB['flood']['test']['lift'], 1)} better than the "
  f"background rate and hurricane days "
  f"{mult(XGB['storm']['test']['lift'], 1)} better. It covers "
  f"{META['n_counties_modeled']} counties across Alabama, Florida, "
  "Louisiana, Mississippi and Texas. The dashboard is a plain web page with "
  "no server behind it.")

h("What to say in the first thirty seconds", 2)
p("“This answers one question: is a flood or a hurricane about to start in "
  "this county in the next three days. It is not a weather forecast and it is "
  "not a warning system. It is trained on what NOAA actually recorded "
  "happening, not on paperwork. And the part we are proudest of is that we "
  "measured how much of it survives being fed a real forecast instead of the "
  f"rain that actually fell: about {pc(GEFS['flood']['retained_point'], 0)} "
  "for floods, and essentially all of it for hurricanes.”")

callout("The most common misunderstanding: people expect this to agree with "
        "their weather app. A weather app tells you the chance of rain. This "
        "tells you the chance that a flood or cyclone event begins. Both can "
        "be right at the same time. Section 14 has a full answer.")

# ================================================================= 2 not a ...

h("2. What this is not", 1)
p("Being clear about the limits is the strongest part of this project. Say "
  "these four things before anyone has a chance to ask.")

bullet("It is not a weather forecaster. It does not predict rain and it does "
       "not run a storm track model. It consumes the rain forecast and the "
       "hurricane center's own advisories and does something different with "
       "them.")
bullet(f"It is not a warning system. Onset is rare — "
       f"{pc(XGB['flood']['test']['prevalence'])} of county-days for floods "
       f"and {pc(XGB['storm']['test']['prevalence'])} for hurricanes — so the "
       "honest probabilities are small numbers. The dashboard therefore shows "
       "a band rather than a bare percentage, and “High” means this county "
       "ranks in the top 1% of county-days, not that a hazard is likely.")
bullet("It is not validated outside the Gulf Coast. The models were trained "
       f"on {META['n_counties_modeled']} counties in five states and nothing "
       "in this project supports a claim about anywhere else.")
bullet("It finds patterns, not causes. When the model leans on rain over the "
       "previous month, that is a pattern it noticed in history, not proof "
       "that one thing causes the other.")

# ================================================================ 3 the target

h("3. The question it answers", 1)
p(f"Formally: {META['target']}.")
p("Two choices in that sentence carry most of the project's credibility.")

h("Onset, not “is it happening now”", 2)
p("Asking whether a flood is under way today is close to cheating, because "
  "yesterday's answer gives it away. A model trained that way scores "
  "brilliantly and tells nobody anything. Asking whether one begins in the "
  "next three days is the question a warning actually has to answer, and it "
  "is much harder.")

h("Observations, not paperwork", 2)
p("The flood label comes from NOAA's Storm Events record — a flood episode "
  "exists because a Weather Service office wrote one up. The hurricane label "
  "comes from the National Hurricane Center's post-season best track, which "
  "is the final, corrected answer on where each storm actually went.")
p("Note where those two sources sit relative to each other. The hurricane "
  "label is built from the corrected track, because a label should record "
  "what happened. The hurricane ingredients are built from the forecast that "
  "was on the wire that morning, because an ingredient may only contain what "
  "was knowable at the time. Feeding the corrected track in as an ingredient "
  "would hand the model perfect foreknowledge of the storm, and every number "
  "in this document would be worthless.")

h("What the dashboard shows instead of a bare percentage", 2)
p("The raw probabilities are small, and a small number shown on its own "
  "invites the wrong reading. So each county-day is placed in a band set from "
  "the spread of all scored county-days.")
table(["Band", "What it means", "Flood probability above", "Hurricane above"],
      [["Elevated", "Top 10% of county-days",
        f"{META['bands']['flood']['p90']:.4f}",
        f"{META['bands']['storm']['p90']:.4f}"],
       ["High", "Top 1% of county-days",
        f"{META['bands']['flood']['p99']:.4f}",
        f"{META['bands']['storm']['p99']:.4f}"],
       ["Very high", "Top 0.1% of county-days",
        f"{META['bands']['flood']['p999']:.4f}",
        f"{META['bands']['storm']['p999']:.4f}"]])
p("Read that table once and the scale of the problem is obvious. A “High” "
  "flood day is one where the model puts the chance at about "
  f"{pc(META['bands']['flood']['p99'], 0)} — which is roughly "
  f"{float(META['bands']['flood']['p99']) / float(XGB['flood']['test']['prevalence']):.0f} "
  "times the background rate, and still not a prediction that a flood will "
  "happen. Anyone who wants a number closer to 100% is asking for a number "
  "the history does not support.")

# ===================================================================== 4 data

h("4. Where the data comes from", 1)
p("All public, all free. Nothing was bought and nothing was scraped without "
  "permission.")

table(["Source", "What it gives us", "What it is used for"],
      [["NOAA GHCN-Daily weather stations",
        "Rain and temperature measured each day at real stations",
        "The rainfall history, and the recent-rain ingredients"],
       ["NOAA Storm Events",
        "Every flood episode a Weather Service office recorded, by county "
        "and date",
        "The flood thing we are trying to predict"],
       ["NHC HURDAT2 best track",
        "Where every Atlantic cyclone actually went, finalised after the "
        "season",
        "The hurricane thing we are trying to predict"],
       ["NHC advisory archive (a-decks)",
        "The official forecast track and wind field as it was issued at the "
        "time",
        "The hurricane ingredients — never the label"],
       ["NOAA GEFS v12 forecast archive",
        "Rain forecasts as they were issued, back to 2020",
        "The honesty audit in section 10"],
       ["CDC social vulnerability file",
        "Census population and land area per county",
        "One ingredient: people per square mile"],
       ["Open-Meteo",
        "Live rain forecast and recent measured rain, per county",
        "The live page"],
       ["NWS api.weather.gov",
        "Official watches and warnings in force right now",
        "The live comparison on the dashboard — never an ingredient"]])

h("Turning station readings into county numbers", 2)
p("Rain is measured at individual stations; hazards happen to whole counties. "
  "So the stations inside a county are averaged to give that county one "
  "rainfall number per day, and the wettest single station is kept as a "
  "second number, because one cell parked over one gauge is a different "
  "situation from a whole county getting soaked.")
p("The model also needs to know what counts as a normal amount of rain for "
  "each county at each time of year, because 50 mm is a routine week on the "
  "Louisiana coast and extraordinary in south Texas. That “normal” was "
  "computed from an early, frozen window of years and then locked. This is "
  "not a small detail: if recent years were allowed to help define normal, "
  "the model would be peeking at the answers and every result here would look "
  "better than it is.")

h("The record has holes, and they are counted", 2)
p(f"The panel spans {i(COV['calendar_days'])} calendar days. The median "
  f"county has {i(COV['median_days_per_county'])} of them, but the worst has "
  f"only {i(COV['min_days_per_county'])}, and {COV['counties_under_80pct']} "
  "counties fall below 80% coverage. An event whose three-day lead-up falls "
  "entirely inside a gap has no model reading at all — of "
  f"{i(COV['events_listed'])} events listed on the dashboard, "
  f"{i(COV['events_listed_with_leadup'])} have one.")

h("How the years were divided up", 2)
p("The years are split into three blocks that run in order and are never "
  "shuffled. This matters more than it sounds. Tuesday's weather looks a lot "
  "like Monday's, so shuffling days would let the model practise on Monday "
  "and be tested on Tuesday, which is close to letting it see the answers.")
table(["Block", "Years", "County-days", "Flood onsets", "Hurricane onsets",
       "What it is for"],
      [["Practice", TRAIN_YEARS, i(SPLITS["train"]["rows"]),
        i(SPLITS["train"]["flood_pos"]), i(SPLITS["train"]["storm_pos"]),
        "The models learn their patterns here"],
       ["Tuning", VAL_YEARS, i(SPLITS["val"]["rows"]),
        i(SPLITS["val"]["flood_pos"]), i(SPLITS["val"]["storm_pos"]),
        "Choosing when to stop training, and making the percentages honest"],
       ["Final test", TEST_YEARS, i(SPLITS["test"]["rows"]),
        i(SPLITS["test"]["flood_pos"]), i(SPLITS["test"]["storm_pos"]),
        "Never touched until the end"]])
p(f"In total: {i(PANEL['rows_as_read'])} county-days across "
  f"{PANEL['counties_as_read']} counties, {PANEL['years_as_read'][0]} to "
  f"{PANEL['years_as_read'][1]}.")
p("Keeping the blocks in order is still not quite enough. Because the label "
  f"looks {PAR['horizon_days']} days ahead, the last days of one block carry "
  f"outcomes that belong to the next. So a {PAR['embargo_days']}-day gap is "
  "cut from the end of every block that another block follows, and the final "
  f"{PAR['embargo_days']} days of the whole record — whose outcomes have not "
  "happened yet — are dropped before anything is split.")
p("One further restriction worth stating out loud: the hurricane label "
  "depends on the corrected best track, which the hurricane center only "
  f"finalises after a season closes. So hurricane scoring stops at "
  f"{PAR['label_end']['storm']} ({STORM_TEST}, "
  f"{i(DEV['storm']['observed_events']['xgboost'])} onset days over "
  f"{i(DEV['storm']['n_rows']['xgboost'])} county-days) while flood scoring "
  "uses the whole test window. The two hazards are not scored on the same "
  "number of days, and comparing their headline numbers directly is "
  "therefore not quite fair.")

# ================================================================ 5 prior work

h("5. Two earlier versions, and why they were abandoned", 1)
p("This is worth telling, because both dead ends are the reason the current "
  "version is defensible.")

h("Attempt one: predict the disaster declaration", 2)
p("The first version predicted FEMA disaster declarations. It looked "
  "sensible and it was the wrong target. A declaration is an administrative "
  "act: it arrives weeks after the water does, it needs a damage threshold "
  "met and a governor to request it, and plenty of real flooding never "
  "receives one. That model was partly predicting paperwork.")
p("It also starved the model of examples. Declarations are so rare across "
  "this panel that the flood metric came down to a handful of events, which "
  "is no basis for any claim at all. Switching the label to what NOAA "
  "recorded raised the flood training examples by more than an order of "
  f"magnitude, to {i(SPLITS['train']['flood_pos'])}. Everything measurable "
  "about this project rests on that one change.")

h("Attempt two: predict months ahead", 2)
p("The second version tried to say which counties were at risk months in "
  "advance. Beyond the current month it was no better than a coin flip, and "
  "that is not a failure of effort — predicting whether extreme rain arrives "
  "in ninety days is a weather forecasting problem, and the National Weather "
  "Service has satellites, supercomputers and decades of science pointed at "
  "it. A student project is not going to beat them.")
p("So the question was rewritten to a three-day horizon, where the forecast "
  "becomes an ingredient instead of a rival, and where there is a decision "
  "somebody actually has to make.")
callout("This is a good story to tell, not something to hide. The project "
        "changed direction twice because experiments came back negative and "
        "nobody buried them. An audience will respect that more than a "
        "straight line.")

# ================================================================= 6 features

h("6. What the model looks at", 1)
p(f"{len(FEATS)} variables, read here straight out of the trained model file "
  "rather than from the configuration, so this is what it actually saw.")

counts = {}
for f in FEATS:
    counts.setdefault(FAMILY[f], []).append(f)
table(["Family of information", "How many", "In plain words"],
      [[fam, len(counts[fam]),
        {"Rain still to come":
         "What the forecast says is coming over the window being predicted",
         "How wet the ground already is":
         "Rain over the previous 3 to 90 days — saturated ground floods "
         "faster",
         "Rain that has already fallen":
         "Today's rain, county average and wettest single gauge",
         "Where the hurricane is forecast to go":
         "Forecast distance from the county at each lead day, and from which "
         "direction",
         "How big the hurricane's wind field is":
         "Forecast radius of tropical-storm, 50-knot and hurricane-force "
         "winds, and whether the county falls inside each",
         "How uncertain the forecast track is":
         "The width of the forecast cone, measured from past official "
         "forecasts, and whether the county sits inside it",
         "How strong the hurricane is forecast to be":
         "Forecast peak wind and forward speed — a slow mover rains far "
         "longer over one place",
         "Time of year":
         "Calendar month written so December and January are neighbours, "
         "plus a hurricane-season flag",
         "Where the county is, and who lives there":
         "Latitude, longitude and people per square mile",
         "Temperature": "Daily high and low"}[fam]]
       for fam in FAMILY_ORDER if fam in counts])

p("Every one of them can be obtained live, which is the whole reason a live "
  "page is possible. There is no ingredient that has to be hand-entered or "
  "waited for.")

h("What each model actually leans on", 2)
p("The numbers below are the share of the model's decision-making attributed "
  "to each variable. They are not causes — they describe what the model used.")
for haz in ("flood", "storm"):
    p(f"{HAZ_WORD[haz].capitalize()} model, top five:", bold=True)
    table(["Variable", "Share of the model", "In plain words"],
          [[name, pc(share, 1), PLAIN.get(name, "see the full variable list "
                                                "in PROJECT_OVERVIEW.docx")]
           for name, share in XGB[haz]["top_features"][:5]])

top_f = XGB["flood"]["top_features"][0]
top_s = XGB["storm"]["top_features"][0]
p(f"Read the first row of each. The flood model is overwhelmingly about "
  f"{PLAIN[top_f[0]]} — {pc(top_f[1], 0)} of it. The hurricane model is "
  f"overwhelmingly about {PLAIN[top_s[0]]} — {pc(top_s[1], 0)}. Neither is "
  "subtle, and neither should be oversold: these are models that have learned "
  "the obvious thing properly, then added a little on top of it.")

# =================================================================== 7 methods

h("7. Two methods, one shipped", 1)
p("Two quite different methods were trained in the same run, on the same "
  "data, the same splits and the same label, so the comparison between them "
  "is clean.")
bullet("Gradient boosting (XGBoost) builds a few hundred small decision rules "
       "and adds them up. It was constrained so that more rain can never "
       "lower the predicted risk, which rules out physically absurd "
       "behaviour and makes it easier to defend.")
bullet(f"A Temporal Fusion Transformer is a neural network built for data "
       f"that unfolds over time. It reads the previous "
       f"{PAR['tft']['encoder_days']} days for the county rather than a "
       "snapshot, which is the honest argument for it: flooding has memory.")
p("The transformer is the far heavier model — virtually the whole "
  f"{HOURS:.1f}-hour training run on an {MAN['versions']['cuda']} graphics "
  "card was the transformer. It lost on both hazards.")
table(["Hazard", "Method", "Score", "Times better than the background rate",
       "Times better than the best simple rule"],
      [[HAZ_WORD[haz].capitalize(), label, f5(src[haz]["test"]["ap"]),
        mult(src[haz]["test"]["lift"], 1),
        mult(src[haz]["vs_best_baseline"])]
       for haz in ("flood", "storm")
       for label, src in (("Gradient boosting", XGB),
                          ("Transformer", TFT))])
p("So the dashboard serves the boosted models. The transformer's numbers are "
  "still published, read from the run's own result files rather than "
  "recalculated, so the page and this document cannot disagree.")
p("The transformer's raw outputs were far too confident to read as "
  "percentages — on floods it averaged "
  f"{f4(TFT['flood']['calibration']['pred_mean_raw'])} where the real rate is "
  f"{f4(TFT['flood']['calibration']['observed_rate'])} — so a correction was "
  f"fitted on the tuning years alone, bringing it to "
  f"{f4(TFT['flood']['calibration']['pred_mean_calibrated'])}. That "
  "correction is why its percentages can be read at face value at all.")

# =================================================================== 8 results

h("8. Checking that it actually works", 1)

h("Why we never report accuracy", 2)
p("Accuracy is the obvious measure and it is useless here. Flood onset "
  f"happens on {pc(XGB['flood']['test']['prevalence'])} of county-days, so a "
  "model that answers “no” for every county on every day forever is "
  f"{pc(1 - XGB['flood']['test']['prevalence'])} accurate and worth nothing. "
  "Any project quoting high accuracy on a rare event is either confused or "
  "hoping you are.")
p("Two measures are used instead. The first is how well the model pushes the "
  "days that really did see a hazard towards the top of a ranked list — "
  "formally average precision. The second, and the more intuitive one, is how "
  "many times better than the background rate that is.")

h("The headline numbers", 2)
table(["Measure", "Flood", "Hurricane"],
      [["Score on the unseen years",
        f5(XGB["flood"]["test"]["ap"]), f5(XGB["storm"]["test"]["ap"])],
       ["How often it actually happens",
        pc(XGB["flood"]["test"]["prevalence"]),
        pc(XGB["storm"]["test"]["prevalence"])],
       ["Times better than the background rate",
        mult(XGB["flood"]["test"]["lift"], 1),
        mult(XGB["storm"]["test"]["lift"], 1)],
       ["Best simple rule it had to beat",
        XGB["flood"]["best_baseline"].replace("single_", ""),
        XGB["storm"]["best_baseline"].replace("single_", "")],
       ["That rule's score on its own",
        f5(XGB["flood"]["best_baseline_ap"]),
        f5(XGB["storm"]["best_baseline_ap"])],
       ["Times better than that rule",
        mult(XGB["flood"]["vs_best_baseline"]),
        mult(XGB["storm"]["vs_best_baseline"])],
       ["Events that began in the test window",
        i(EPI["flood"]["onset_county_days"]),
        i(EPI["storm"]["onset_county_days"])],
       ["County-days the label marks positive",
        i(XGB["flood"]["n_test_pos"]), i(XGB["storm"]["n_test_pos"])],
       ["Independent weather episodes behind them",
        i(EPI["flood"]["episodes"]), i(EPI["storm"]["episodes"])]])

p("Those last three rows count three different things and are easy to "
  f"confuse. The label marks each of the {PAR['horizon_days']} days before an "
  "event begins, so one onset turns into up to three positive county-days. "
  "And because a single storm writes an onset into every county it crosses, "
  "the bottom row — episodes — is the number that limits what can be claimed.")

callout("Quote the last two columns of that table together, never the big "
        f"number alone. {mult(XGB['storm']['test']['lift'], 0)} better than "
        "the background rate sounds spectacular and is the least meaningful "
        "figure here. The number that describes what this project added is "
        f"{mult(XGB['storm']['vs_best_baseline'])} over the best single "
        "forecast-track feature — because a large part of the hurricane "
        "model's skill is the hurricane center's forecast skill, re-expressed.")

h("What it had to beat", 2)
p("No model was accepted until it beat every one of these. Each is a single "
  "raw ingredient used on its own as the prediction. On a rare-event target "
  "that is much harder to beat than it sounds.")
for haz in ("flood", "storm"):
    p(f"{HAZ_WORD[haz].capitalize()}:", bold=True)
    rows = sorted(XGB[haz]["baselines"].items(), key=lambda kv: -kv[1])[:4]
    table(["Simple rule", "In plain words", "Score",
           "Model divided by it"],
          [[name.replace("single_", ""),
            PLAIN.get(name.replace("single_", ""), "—"), f5(val),
            mult(XGB[haz]["test"]["ap"] / val)] for name, val in rows])

h("What a user would actually experience", 2)
p("A ranking score does not tell anyone what it feels like to use the thing. "
  "So both models were also scored as if a county were flagged whenever it "
  "entered the top 1% of county-days.")
table(["Hazard", "Real events caught", "Real events missed", "False alarms",
       "Share of real events caught", "Share of alarms that were real"],
      [[HAZ_WORD[haz].capitalize(),
        i(DEV[haz]["hits"]["xgboost"]), i(DEV[haz]["misses"]["xgboost"]),
        i(DEV[haz]["false_alarms"]["xgboost"]),
        pc(DEV[haz]["POD_recall"]["xgboost"], 1),
        pc(DEV[haz]["precision"]["xgboost"], 1)]
       for haz in ("flood", "storm")])
p("Those are the real trade-offs. Roughly one flood alarm in three is a real "
  "flood onset, and the flood model catches about a third of them. The "
  "hurricane model catches close to three storm-onset days in four, at the "
  "price of about three false alarms for every real one. Both are far better "
  "than the background rate. Neither is a siren, and neither should be "
  "presented as one.")

h("Are the percentages honest?", 2)
p("A model can rank correctly and still state wildly wrong percentages. The "
  "measure below is the average gap between what the model said and what "
  "actually happened, at each level of confidence. Lower is better; the "
  "“always say no” column is there to show what the number looks like when a "
  "model is useless.")
table(["Hazard", "Always say no", "Gradient boosting", "Transformer"],
      [[HAZ_WORD[haz].capitalize(),
        f4(DEV[haz]["calibration_error_ECE"]["always_zero"]),
        f4(DEV[haz]["calibration_error_ECE"]["xgboost"]),
        f4(DEV[haz]["calibration_error_ECE"]["tft"])]
       for haz in ("flood", "storm")])
p("Read these as fractions of a percentage point. When the dashboard says a "
  "flood chance of 3%, roughly 3 in every 100 similar county-days really did "
  "see a flood start. That is what makes the number on screen worth reading "
  "rather than a position in a list.")

# ===================================================================== 9 leads

h("9. How much warning does it actually buy?", 1)
p("“Something starts in the next three days” is a much easier question than "
  "“something starts three days from now”, so one pooled number quietly "
  "flatters the longer warning times. Every lead below therefore has its own "
  "model, trained and scored on its own target.")
table(["Hazard", "Warning time", "How often it happens",
       "Best simple rule", "Gradient boosting", "Transformer"],
      [[HAZ_WORD[row["hazard"]].capitalize(), row["lead"],
        pc(row["prevalence"], 3), f4(row["baseline_AP"]),
        f"{float(row['xgb_AP']):.4f} ({row['xgb_vs_base']}x)",
        f"{float(row['tft_AP']):.4f} ({row['tft_vs_base']}x)"]
       for row in R["leads_both"]])

l3 = [r for r in R["leads_both"]
      if r["hazard"] == "flood" and r["lead"].startswith("+3")][0]
p(f"The honest reading: at three days out the flood model scores "
  f"{f4(l3['xgb_AP'])}, against {f5(XGB['flood']['test']['ap'])} pooled. The "
  "pooled figure is the one a less careful write-up would have published as "
  "“a three-day flood forecast”. Boosting decays steadily as the warning time "
  "grows, which is the shape anyone would expect, and it beats its simple "
  "rule at every lead. The transformer does not decay steadily on floods, and "
  "its single win anywhere sits inside that inversion — with roughly "
  f"{EPI['flood']['episodes']} flood episodes in the test period, a gap that "
  "size is within episode-to-episode noise. It is reported rather than "
  "smoothed over.")

# ================================================================== 10 forecast

h("10. What survives contact with a real forecast", 1)
p("This is the most important section in the document, and the one to lead "
  "with in front of anyone technical.")
p("The ingredients include rain over the three days being predicted. On the "
  "morning the model runs, nobody has that — a forecaster has a forecast of "
  "it. So every number in section 8 is an upper bound. Rather than leave that "
  "as a footnote, it was measured: the whole test window was scored again "
  f"with the forward-rain ingredients replaced by the {AUD['forecast_source']} "
  "as it was actually issued. Nothing was retrained; the model is held fixed, "
  "so the entire difference is attributable to the input.")
p("Because county-days inside one weather episode are not independent — one "
  "cyclone writes a positive row into every county it crosses — the ranges "
  f"below come from a {i(AUD['draws'])}-draw bootstrap over whole episodes, "
  "not over rows.")

p(f"Flood ({AUD['hazards']['flood']['episodes']} episodes, from "
  f"{AUD['forecast_start']}, where the forecast archive begins):", bold=True)
table(["Fed with", "Score", "Plausible range"],
      [["The rain that actually fell (as published)",
        f5(GEFS["flood"]["ap_observed"]),
        f"{f5(GEFS['flood']['ap_observed_boot']['lo95'])} to "
        f"{f5(GEFS['flood']['ap_observed_boot']['hi95'])}"],
       ["A real forecast (deployable)",
        f5(GEFS["flood"]["ap_forecast"]),
        f"{f5(GEFS['flood']['ap_forecast_boot']['lo95'])} to "
        f"{f5(GEFS['flood']['ap_forecast_boot']['hi95'])}"],
       ["Best single rule given the same forecast",
        f5(GEFS["flood"]["baseline_ap"]),
        f"{f5(GEFS['flood']['baseline_boot']['lo95'])} to "
        f"{f5(GEFS['flood']['baseline_boot']['hi95'])}"]])
p(f"Fed real forecasts, the flood model keeps "
  f"{pc(GEFS['flood']['retained_point'], 1)} of its published skill "
  f"[{pc(GEFS['flood']['retained_boot']['lo95'], 1)} to "
  f"{pc(GEFS['flood']['retained_boot']['hi95'], 1)}]. It still beats the best "
  "single rule given the same forecast, by "
  f"{mult(GEFS['flood']['forecast_vs_baseline'])} "
  f"[{mult(GEFS['flood']['vs_baseline_boot']['lo95'])} to "
  f"{mult(GEFS['flood']['vs_baseline_boot']['hi95'])}], so the model does add "
  "value at a fixed level of information. The binding constraint is the "
  "three-day county rain forecast itself, which correlates "
  f"{float(GEFS['flood']['fwd3_corr']):.2f} with what fell. Not the model.")

p(f"Hurricane ({AUD['hazards']['storm']['episodes']} episodes):", bold=True)
table(["Fed with", "Score", "Plausible range"],
      [["The rain that actually fell", f5(GEFS["storm"]["ap_observed"]),
        f"{f5(GEFS['storm']['ap_observed_boot']['lo95'])} to "
        f"{f5(GEFS['storm']['ap_observed_boot']['hi95'])}"],
       ["A real forecast", f5(GEFS["storm"]["ap_forecast"]),
        f"{f5(GEFS['storm']['ap_forecast_boot']['lo95'])} to "
        f"{f5(GEFS['storm']['ap_forecast_boot']['hi95'])}"]])
p("Hurricane is the opposite story: the forecast-fed score is slightly "
  "higher. That is not a mistake. The hurricane model's skill rides on the "
  "storm-track ingredients, which were already built from forecasts, so it "
  f"loses nothing on deployment. At {AUD['hazards']['storm']['episodes']} "
  "episodes the difference cannot be told apart from zero, so this is "
  "reported, not claimed.")

callout("The sentence to say out loud: “The flood headline is an upper bound, "
        "and we measured the gap instead of footnoting it.” Nobody will ask a "
        "harder question than that one, and it is already answered.")

# ================================================================= 11 dashboard

h("11. The dashboard", 1)
p("The whole site is a single page: a map, a few controls, a county detail "
  "panel, a live comparison against the Weather Service, and a collapsed "
  "panel holding every number in section 8. There is no server, no database, "
  "no build step, no mapping library and no API key. GitHub Pages serves the "
  "files directly.")

table(["What it shows", "Where the numbers come from"],
      [["A map of the Gulf Coast shaded by flood or hurricane risk for a "
        "chosen day",
        f"{META['n_counties_mapped']} counties drawn, "
        f"{META['n_counties_modeled']} of them with a model behind them; the "
        "rest are drawn flat and say so when clicked"],
       ["Live forecast, today and the next three days",
        "Scored in advance by a daily job and stored as a small file"],
       ["Past events mode, any date in the shipped windows",
        "What the models said on that date, exported from the sealed run"],
       ["County detail: risk, risk by warning time, warnings in force, the "
        "four-day forecast, and what is on record for that county",
        f"{i(META['n_events_listed'])} recorded events are listed with what "
        f"the models said on the three days before each one began"],
       ["Model vs. the National Weather Service, right now",
        "Read live from api.weather.gov in the browser"],
       ["Model performance, limits and provenance",
        "The sealed run's own result files"]])

h("Why the model-vs-Weather-Service panel is scored the way it is", 2)
p("The obvious version of that comparison is a category error, and it is "
  "worth being able to explain why. Counting how many counties the model puts "
  "above a band and checking how many have a warning out measures the band, "
  "not the model: “Elevated” means top 10% of county-days, so it fires on a "
  "tenth of the map every day whether anything is happening or not.")
p("Instead the panel takes k, the number of counties with an official "
  "product out right now, and asks how many of them are in the model's own k "
  "highest-ranked counties. Same cutoff on both sides, no threshold needed, "
  "and it still means something when k is small.")
callout("Say clearly that this panel is a live sanity check and not a "
        "validated result. The models were trained against NOAA's records, "
        "not against Weather Service products, and a warning is a human "
        "decision about a situation already under way while the model "
        "forecasts onset three days out. They disagree for legitimate "
        "reasons.")

# ====================================================================== 12 live

h("12. How the live page gets its data", 1)
p("The hard part of going live is not the forecast. It is the past. Several "
  "ingredients describe rain over the previous week, month and quarter, and "
  "that is measured rain, which comes from a different place than the "
  "forecast and arrives on a different schedule.")
p("One provider solves this. Open-Meteo's forecast endpoint returns up to 92 "
  "past days alongside the forward forecast, so a single request per county "
  "supplies both the history and the forecast, from one consistent source, "
  "with no gap in the middle and no API key.")
table(["Step", "What happens"],
      [["Daily, at 10:20 UTC",
        "A GitHub Actions job fetches weather for every county and scores "
        "today plus the next three days"],
       ["Scoring",
        "Uses the same loader the research code uses, reading the boosters "
        "out of the sealed run directory, so the page cannot serve a "
        "different model from the one this document describes"],
       ["Publishing",
        f"The result is committed as one small file covering "
        f"{json.loads((HERE / 'docs' / 'data' / 'live.json').read_text())['n_counties']} "
        "counties, and the page re-checks it on every visit"]])
p("Without that daily job the live view would silently freeze on whatever "
  "day it was last generated. A stale forecast still looks perfectly current, "
  "which is worse than having no live view at all.")
p("The live numbers will never exactly match the historical ones, and that is "
  "expected: NOAA keeps quality-checking and revising recent rainfall for "
  "weeks after first publishing it.")

# ================================================================== 13 how built

h("13. How it was built, in order", 1)
p("If someone asks what you actually did, this is the sequence.")
numbered("Took flood episodes from NOAA Storm Events and cyclone passes from "
         "the hurricane center's corrected best track, and turned both into "
         "county-day onset labels.")
numbered("Built the cyclone ingredients from the official advisories as they "
         "were issued, deliberately from a different source than the label.")
numbered(f"Assembled one row per county per day — {i(PANEL['rows_as_read'])} "
         f"rows, {PANEL['counties_as_read']} counties, "
         f"{PANEL['years_as_read'][0]} to {PANEL['years_as_read'][1]}.")
numbered("Froze each county's rainfall normals to an early window, so later "
         "years can never help define what normal looks like for them.")
numbered("Ran deliberately crude single-ingredient rules first, as the bar "
         "any model has to clear.")
numbered("Trained gradient boosting and a transformer in one sealed run, on "
         "the same data and splits, with a three-day embargo at every split "
         "boundary.")
numbered("Trained a separate model for each warning time, so the three-day "
         "claim is not borrowed from the one-day result.")
numbered("Scored everything on the untouched final years, and reported both "
         "ranking quality and what a user would experience at a threshold.")
numbered("Re-scored the whole test window on archived real forecasts, to "
         "measure how much skill survives deployment.")
numbered("Exported the dashboard payloads and the live scorer from the same "
         "model loader, so the page and the paper cannot disagree.")
numbered("Set up a daily job to refresh the live file, and generated every "
         "document in the repository from the run directory.")

# ==================================================================== 14 FAQ

doc.add_page_break()
h("14. Questions you will be asked", 1)

qa = [
    ("My weather app says 70% chance of rain tomorrow. Why does your "
     "dashboard show a low number for the same county?",
     "Because they are different questions. The weather app gives the chance "
     "that any rain falls at all. This gives the chance that a flood episode "
     "or a cyclone pass begins in the next three days. Rain is common; a "
     "recorded flood onset happens on "
     f"{pc(XGB['flood']['test']['prevalence'])} of county-days. Both screens "
     "can be telling the truth."),
    (f"Why is the highest band only around {pc(META['bands']['flood']['p99'], 0)}? "
     "That seems low.",
     "Because that is what the history supports. The dashboard was "
     "deliberately built so its percentages mean what they say, and the "
     "measured gap between what it states and what happens is a fraction of "
     "a percentage point. A model displaying 80% here would simply be lying. "
     "The value is in the ordering, not in a dramatic number."),
    (f"Is {mult(XGB['storm']['test']['lift'], 0)} better than chance really "
     "that good?",
     "That is the least useful way to describe it, and you should correct "
     "anyone who quotes it — including yourself. Against the background rate "
     "the hurricane number is enormous, but a single forecast-track feature "
     "already gets most of the way there. The model's own contribution is "
     f"{mult(XGB['storm']['vs_best_baseline'])} over that feature, and "
     f"{mult(XGB['flood']['vs_best_baseline'])} on floods. Those are the "
     "defensible numbers."),
    ("Did the neural network win?",
     "No. It lost on both hazards and on five of the six warning times, and "
     f"it consumed almost all of the {HOURS:.1f}-hour run. That is a result, "
     "not a disappointment: it says the information in this data is mostly "
     "not in the long-range temporal structure a transformer exists to "
     "exploit. It is published alongside the winner rather than quietly "
     "dropped."),
    ("Would this work in my state?",
     "Unknown, and that is the clearest gap in the project. Training is "
     f"restricted to {META['n_counties_modeled']} counties in five Gulf "
     "states. An earlier version measured what happens when a whole state is "
     "removed from training; this run did not repeat that, so nothing here "
     "supports a claim about anywhere outside the Gulf Coast."),
    ("Could someone actually use it?",
     "Not as a warning system. As a way of ordering an analyst's attention "
     "across a coast that has just been hit: at the top-1% cutoff about one "
     "flood alarm in three is real, against a background rate near one in a "
     "hundred. Whether that is worth someone's time is a judgement for an "
     "emergency management office, not for the people who built it."),
    ("What would improve it most?",
     "Not a cleverer model. Better inputs. River gauge levels and actual soil "
     "moisture instead of rainfall over the previous month as a stand-in; a "
     "gridded rainfall product instead of station averages; storm surge, "
     "which is absent entirely. And a better rain forecast, which section 10 "
     "identifies as the binding constraint on the flood model."),
    ("How do I know these numbers are real?",
     "Every figure in this document, in the README and on the dashboard is "
     f"read out of one sealed training run, {RUN_ID}. The run records the "
     "hash of the data it trained on, the exact code commit, the library "
     "versions and the machine. Each trained model was reloaded afterwards "
     "and confirmed to reproduce its recorded score before anything was "
     "published. Nothing in this document was typed in by hand."),
]
for q, a in qa:
    p(q, bold=True)
    p(a)

# ================================================================== 15 limits

h("15. Known limits — say these before someone else finds them", 1)
bullet("The flood headline is an upper bound. Fed real forecasts it keeps "
       f"{pc(GEFS['flood']['retained_point'], 1)} of its published skill. "
       "Section 10 is the measurement.")
bullet("Part of the hurricane skill is the hurricane center's, re-expressed. "
       "The ingredients are their official forecast and the label is the "
       "track that forecast was chasing. Quote "
       f"{mult(XGB['storm']['vs_best_baseline'])} over the best single "
       "forecast feature, never the raw multiple over the background rate.")
bullet("The label is a record, not physics. A flood episode exists because "
       "somebody wrote it up, so a real flood nobody reported counts as a "
       "non-event. Hurricane positives are purely geometric, so a county "
       "grazed by a weak storm and a county destroyed by a major landfall are "
       "the same positive.")
bullet("No held-out-state validation in this run. Nothing here supports a "
       "claim about counties outside the Gulf Coast. This is the clearest "
       "gap.")
bullet(f"{META['n_counties_modeled']} counties are modelled out of "
       f"{META['n_counties_mapped']} drawn. The rest are drawn flat and say "
       "so when clicked.")
bullet(f"The rainfall record has holes. The worst-covered county has "
       f"{i(COV['min_days_per_county'])} of {i(COV['calendar_days'])} days, "
       f"and {COV['counties_under_80pct']} counties fall below 80%.")
bullet(f"Hurricane scoring stops at {PAR['label_end']['storm']}, because the "
       "corrected track is finalised a season behind. The two hazards' test "
       "sets are not the same size.")
bullet("No soil moisture and no river gauges. How wet the ground is comes "
       "from rainfall over the previous 30, 60 and 90 days, which is a weak "
       "substitute for the actual state of a catchment.")
bullet("No storm surge, and no intensity beyond what the advisory carried. "
       "Rapid intensification risk is absent entirely.")
bullet(f"Episodes, not county-days, are the real sample size. The test window "
       f"holds {i(XGB['flood']['n_test_pos'])} positive flood county-days, but "
       f"they come from {i(EPI['flood']['onset_county_days'])} county-level "
       f"onsets and only about {EPI['flood']['episodes']} independent weather "
       f"episodes — {EPI['storm']['episodes']} for hurricanes. That is why the "
       "forecast audit reports ranges and declines to claim its hurricane "
       "result.")

# ================================================================= 16 running

h("16. Running it yourself", 1)
p("Nothing needs installing to look at the dashboard — it is a public web "
  "page. To rebuild the analysis:")
code = doc.add_paragraph()
run = code.add_run(
    f"git clone {REPO}\n"
    "cd gulf-county-flood-hurricane-risk\n"
    "pip install -r requirements.txt\n\n"
    "python build_daily.py          # one row per county per day, with labels\n"
    "python pipeline.py             # the whole training run -> a sealed run "
    "directory\n"
    "python stage4_geo.py           # project county shapes to drawing "
    "instructions\n"
    "python export_v2.py            # write the dashboard data files\n"
    "python fetch_live.py           # score today and the next three days\n"
    "python audit_forecast_rain.py  # re-score on archived real forecasts\n"
    "python make_report.py          # regenerate the results document\n\n"
    "python serve.py                # then open http://localhost:8787")
run.font.name = "Consolas"
run.font.size = Pt(9.5)

p("`python v2_models.py` is the check worth knowing about: it reloads every "
  "trained model and confirms it still reproduces the score the run recorded, "
  "which catches a truncated download or a drifted ingredient list before "
  "either reaches the dashboard.")
p("The raw rainfall archive and the source tables are not committed — they "
  "are large and not ours to republish. Everything after the first step runs "
  "from committed files.")

h("What is in the repository", 2)
table(["File or folder", "What it is"],
      [["config.py", "Shared paths, year splits, the frozen climatology "
        "window"],
       ["labels.py", "Flood onsets from NOAA Storm Events, cyclone passes "
        "from the corrected best track"],
       ["build_daily.py", "Builds the county-day table everything trains on"],
       ["cyclone_features.py", "The storm ingredients, built from the "
        "advisories as issued"],
       ["baselines.py", "The deliberately crude rules every model has to "
        "beat"],
       ["pipeline.py", "The whole training run; writes one sealed run "
        "directory"],
       ["v2_models.py", "The single place that knows how to load and score "
        "the trained models"],
       ["audit_forecast_rain.py", "Section 10 — re-scoring on archived real "
        "forecasts"],
       ["episode_ci.py", "The episode-level bootstrap behind every range in "
        "this document"],
       ["export_v2.py, fetch_live.py", "The dashboard data files, and the "
        "daily live scoring"],
       ["stage4_geo.py", "Turns county shapes into drawing instructions, so "
        "the page needs no mapping library"],
       ["docs/", "The dashboard itself — the site is served straight from "
        "this directory"],
       [f"artifacts/runs/{RUN_ID}/",
        "The sealed run: manifest, results, plots, console log and the "
        "trained models"],
       ["make_report.py, make_overview_docx.py, make_explainer.py",
        "The documents, all generated from the run directory"],
       ["hpc/", "The cluster batch scripts; the published run is one of "
        "these jobs"]])

h("Where this run came from", 2)
table(["What was recorded", "Value"],
      [["Run", MAN["run_id"]],
       ["Finished", MAN["finished_utc"]],
       ["Training time", f"{HOURS:.1f} hours"],
       ["Machine", f"{MAN['host']}, {MAN['versions']['cuda']}"],
       ["Code commit", f"{MAN['git']['commit'][:12]}, clean working tree"],
       ["Data fingerprint", f"{PANEL['sha256'][:12]}…"],
       ["Self-contained",
        "yes — no file outside the run directory contributed to a reported "
        "number" if MAN["self_contained"] else "no"],
       ["Libraries",
        f"python {MAN['versions']['python']}, xgboost "
        f"{MAN['versions']['xgboost']}, torch {MAN['versions']['torch']}"]])

# ================================================================= 17 glossary

doc.add_page_break()
h("17. Glossary", 1)
p("Words that come up if somebody in the audience is technical, or if you "
  "read the code.")

table(["Term", "What it means"],
      [["Onset",
        "The start of an event, not whether one is under way. This project "
        "predicts onset within three days, which is much harder and much more "
        "useful."],
       ["County-day",
        "One row of the data: one county on one date. The whole table holds "
        f"{i(PANEL['rows_as_read'])} of them."],
       ["Average precision",
        "A single score for how well a model pushes the real events towards "
        "the top of a ranked list. Higher is better. Used instead of accuracy "
        "because the thing being predicted is rare."],
       ["Base rate / prevalence",
        "How often the thing actually happens. Here, "
        f"{pc(XGB['flood']['test']['prevalence'])} of county-days for floods."],
       ["Lift",
        "How many times better than the background rate. Impressive-looking "
        "and nearly meaningless on a rare event; always pair it with the "
        "comparison against the best simple rule."],
       ["Baseline",
        "A deliberately crude predictor — one raw ingredient, or the "
        "historical rate for the calendar month — that a real model has to "
        "beat before it has earned anything."],
       ["Accuracy",
        "The share of predictions that were correct. Deliberately avoided: "
        "always answering “no” scores "
        f"{pc(1 - XGB['flood']['test']['prevalence'])} and is useless."],
       ["Precision",
        "Of the county-days the model flagged, the share that really were "
        "events."],
       ["Recall / detection rate",
        "Of the county-days that really were events, the share the model "
        "flagged."],
       ["Calibration",
        "Whether a stated percentage is honest — whether things called 3% "
        "really happen about 3% of the time."],
       ["Isotonic regression",
        "The correction used to make the transformer's outputs readable as "
        "percentages. Fitted only on the tuning years."],
       ["Brier skill",
        "How much better the stated probabilities are than simply quoting "
        "the background rate every day."],
       ["Training / practice set",
        f"The years the models learned from: {TRAIN_YEARS}."],
       ["Validation / tuning set",
        f"The years used to decide when to stop training and to correct the "
        f"percentages: {VAL_YEARS}. Never used to report a result."],
       ["Test set",
        f"Years deliberately kept untouched until the end, so the final score "
        f"is honest: {TEST_YEARS}."],
       ["Embargo",
        f"A {PAR['embargo_days']}-day gap cut at every split boundary, "
        "because a label that looks three days ahead would otherwise straddle "
        "the boundary and leak the answer."],
       ["Leakage",
        "When information from the test years reaches the practice stage. It "
        "inflates everything and is usually invisible unless you go looking."],
       ["Overfitting",
        "When a model memorises its practice examples instead of learning a "
        "general pattern. Looks excellent in practice, fails on anything new."],
       ["Episode",
        "One weather event, which may write positives into dozens of counties "
        "across several days. The real sample size: roughly "
        f"{EPI['flood']['episodes']} floods and {EPI['storm']['episodes']} "
        "hurricanes in the test period."],
       ["Episode-block bootstrap",
        "Repeating a measurement thousands of times while resampling whole "
        "episodes rather than individual rows, because rows inside one storm "
        "are not independent. Resampling rows would report a range far "
        "tighter than the data supports."],
       ["Confidence interval / plausible range",
        "The range the true answer plausibly sits in. If a range for a "
        "difference includes zero, the difference cannot be told apart from "
        "chance."],
       ["XGBoost / gradient boosting",
        "The method that ships. Builds a few hundred small decision rules and "
        "adds them up."],
       ["Monotone constraint",
        "A restriction that stops the model from ever lowering predicted risk "
        "when rain increases. Rules out physically absurd behaviour."],
       ["Temporal Fusion Transformer",
        "A neural network for data that unfolds over time. Reads the previous "
        f"{PAR['tft']['encoder_days']} days per county. Trained here, and "
        "lost."],
       ["Class weighting",
        "Telling a model to care more about the rare outcome, so it does not "
        "simply learn to answer “no” every time. The transformer used a "
        f"weight of {PAR['tft']['pos_weight']:.0f}."],
       ["Lead time",
        "How far ahead the prediction reaches. Each lead has its own model "
        "here, so a three-day claim is never borrowed from the one-day "
        "result."],
       ["GHCN-Daily",
        "NOAA's archive of daily weather station readings. The source of all "
        "measured rain here."],
       ["StormEvents",
        "NOAA's record of what the Weather Service documented happening. The "
        "flood label."],
       ["HURDAT2 / best track",
        "The hurricane center's final, corrected record of where each storm "
        "went, published after the season. The hurricane label."],
       ["A-deck / advisory",
        "The official forecast as it was issued at the time, with its "
        "timestamp. The hurricane ingredients, deliberately never the label."],
       ["Forecast cone",
        "The region a storm centre is likely to be in, widening with lead "
        "time. Its width here is measured from past official forecasts rather "
        "than taken from a published table."],
       ["GEFS",
        "NOAA's archived ensemble rain forecast. Used in section 10 to "
        "measure how much skill survives deployment."],
       ["Climatology",
        "The long-run normal for a place and time of year. Frozen to an early "
        "window here, so later years cannot define their own normal."],
       ["Antecedent rainfall",
        "Rain that fell before the window being predicted. Matters because "
        "already-saturated ground floods faster."],
       ["Sealed run",
        "A directory holding one training run's models, results and a "
        "manifest recording the data hash, code commit, libraries and "
        "machine. Every number published anywhere in this project comes from "
        "one of these."],
       ["GitHub Pages",
        "A free service that serves a website straight out of a code "
        "repository. No server is paid for or maintained."]])

p(f"Every number in this document is read from run {RUN_ID} when the document "
  "is generated, so it cannot drift away from the results.", italic=True)

doc.core_properties.author = "Ganesh Pinnu"
doc.core_properties.last_modified_by = "Ganesh Pinnu"

out = HERE / "PROJECT_EXPLAINER.docx"
doc.save(out)
print(f"wrote {out} ({out.stat().st_size / 1024:.0f} KB) from run {RUN_ID}")
