#!/usr/bin/env python3
"""
Tables and figures for the protein claim (health halo) survey.

What it does, in order:
    1. reads the survey file (one row per person, columns q1 ... q20)
    2. adds the scores and English labels (prepare)
    3. builds 7 tables and 5 figures
    4. writes them into one Word file (Tables_and_Figures.docx) and saves the figures as PNG

Usage:
    python survey_report.py data/gastdata.xlsx --out outputs
"""

import argparse
from dataclasses import dataclass
from pathlib import Path

import matplotlib
matplotlib.use("Agg")   # no pop-up windows, the figures are only saved to files
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from matplotlib.patches import Patch
from scipy import stats

MINUS = "\u2212"   # a proper minus sign, used for negative correlations in the tables



# --- PART 1. SETTINGS ---


# columns that must exist in the data file
REQUIRED_COLUMNS = ["q1", "q2", "q3", "q4"] + [f"q{i}" for i in range(5, 19)] + ["q19", "q20"]

# Turkish answers in the data file -> English labels shown in the tables.
# An answer is recognised by its first letters, so the long texts do not have to be typed in full.
GENDER_MAP = [("Kadın", "Women"), ("Erkek", "Men"), ("Belirtmek", "Prefer not to say")]

SPORT_MAP = [("Hayır", "No regular exercise"),
             ("Evet, haftada 1-2", "1-2 days per week"),
             ("Evet, haftada 3", "3+ days per week")]

Q4_MAP = [("Lezzet", "Taste / prior experience"),
          ("Fiyat", "Price / discount"),
          ("Marka", "Brand recognition"),
          ("Arka", "Back-of-pack nutrition table"),
          ("Ön", "Front-of-pack claims")]

Q19_MAP = [("Düşük", "Low"), ("Orta", "Medium"), ("Yüksek", "High"), ("Fikrim", "Don't know")]

Q20_MAP = [("Kesinlikle", "Definitely would not buy"),
           ("Tereddüt", "Would hesitate but might still buy"),
           ("Kararım", "Decision unchanged; protein amount sufficient"),
           ("Zaten", "Had already expected these values")]

# the order in which the categories are shown in the tables
ORD_AGE = ["18-24", "25-34", "35-44", "45-54", "54+"]
ORD_SPORT = [english for _, english in SPORT_MAP]
ORD_Q4 = [english for _, english in Q4_MAP]
ORD_Q19 = [english for _, english in Q19_MAP]
ORD_Q20 = [english for _, english in Q20_MAP]

# the 5 age bands are merged into 3 groups (small groups are combined)
AGE_COLLAPSE = {"18-24": "18-24", "25-34": "25-44", "35-44": "25-44", "45-54": "45+", "54+": "45+"}

# which questions make up the two scores
HALO_ITEMS = ["q6", "q7", "q8", "q11"]   # halo score = mean of these four
SCRUTINY_ITEMS = ["q12", "q14"]          # scrutiny score = mean of these two

# the statements of the Likert items.
# column -> (code shown in the table, full statement, short label used in Figure 1)
ITEMS = {
    "q5": ("Q5", "How often do you read the ingredients and nutrition table on the back? (1 = never, 5 = always)", "Check back label (frequency)"),
    "q6": ("Q6", "Foods with a 'high protein' claim are healthier than standard counterparts", "Claim = healthier"),
    "q7": ("Q7", "I assume a high-protein product is also low in sugar and fat", "Assume low sugar/fat"),
    "q8": ("Q8", "Even if I do not exercise, I feel I eat healthier when a snack carries a protein claim", "Feel healthier even without exercise"),
    "q9_r": ("Q9r", "A front-of-pack protein claim reduces my need to check ingredients (reverse-coded)", "Claim reduces need to check (rev.)"),
    "q10": ("Q10", "I can eat larger portions of products labelled high-protein", "Can eat larger portions"),
    "q11": ("Q11", "A protein claim creates a positive impression of product quality", "Claim signals quality"),
    "q12": ("Q12", "I do not always fully trust protein claims on packaging", "Do not fully trust claims"),
    "q13": ("Q13", "I expect protein-claim products to cost more than regular counterparts", "Expect higher price"),
    "q14": ("Q14", "Even with a protein claim, I do not buy without checking sugar, fat or calories", "Check sugar/fat/kcal anyway"),
    "q15": ("Q15", "High-protein-claim products are generally highly processed and contain additives", "Claimed products are ultra-processed"),
    "q16": ("Q16", "A protein claim justifies a small price difference for me", "Claim justifies small price gap"),
    "q17": ("Q17", "Between two similar products, I am more likely to choose the one with a protein claim", "Choose claimed product (two similar)"),
    "q18": ("Q18", "Health rating of the pictured product (1 = not at all healthy, 5 = very healthy)", "Health rating of pictured product"),
}

# the variables of the correlation table (column name, row label in the table)
CORR_VARS = [("halo", "1. Halo score"),
             ("scrutiny", "2. Scrutiny score"),
             ("q5", "3. Q5 Label checking"),
             ("q17", "4. Q17 Choose claimed product"),
             ("q18", "5. Q18 Health rating"),
             ("q19_code", "6. Q19 Estimated sugar-salt level")]


# --- PART 2. SMALL CONTAINERS FOR A TABLE AND A FIGURE ---

# A TableSpec keeps everything one Word table needs.
@dataclass
class TableSpec:
    title: str       # the title written above the table
    frame: object    # the table itself (a pandas DataFrame)
    note: str        # the note written below the table
    widths_cm: list  # width of each column in cm


# A FigureSpec keeps everything one figure needs.
@dataclass
class FigureSpec:
    path: Path       # where the PNG file is saved
    caption: str     # the caption written below the figure
    width_cm: float  # width of the picture in the Word file


# --- PART 3. READING AND PREPARING THE DATA ---

def load_data(path, sheet=0):
    """Read an Excel (.xlsx/.xls) or a CSV file."""
    path = Path(path)
    if path.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(path, sheet_name=sheet)
    # for csv the separator (comma or semicolon) is detected automatically
    return pd.read_csv(path, sep=None, engine="python", encoding="utf-8")


def map_by_prefix(series, rules):
    """Turn Turkish answers into English labels by looking at the first letters.
    An answer that matches no rule becomes NaN (empty)."""

    def translate_one(value):
        if isinstance(value, str):                    # empty cells are not text, skip them
            for prefix, english in rules:
                if value.startswith(prefix):          # does the answer start with this prefix?
                    return english
        return np.nan

    return series.map(translate_one)


def prepare(raw):
    """Check the columns, add the scores and the English labels. Returns a new table
    (the original data is not changed)."""

    # 1) are all the needed columns there?
    missing = [c for c in REQUIRED_COLUMNS if c not in raw.columns]
    if missing:
        raise ValueError(f"Missing columns: {missing}. Expected q1..q20 (see README).")

    df = raw.copy()

    # 2) reverse coding and scores
    df["q9_r"] = 6 - df["q9"]                           # reverse-code Q9 (5-point scale)
    df["halo"] = df[HALO_ITEMS].mean(axis=1)            # health halo score
    df["scrutiny"] = df[SCRUTINY_ITEMS].mean(axis=1)    # claim scrutiny score
    df["age_group"] = df["q1"].map(AGE_COLLAPSE)        # 5 age bands -> 3 groups

    # 3) English labels: column in the data file, new column name, translation rules
    translations = [("q2", "gender_en", GENDER_MAP),
                    ("q3", "sport_en", SPORT_MAP),
                    ("q4", "q4_en", Q4_MAP),
                    ("q19", "q19_en", Q19_MAP),
                    ("q20", "q20_en", Q20_MAP)]

    for column, new_column, rules in translations:
        df[new_column] = map_by_prefix(df[column], rules)

        # if there are answers but none was recognised, the texts in the file are different
        if df[column].notna().any() and df[new_column].isna().all():
            raise ValueError(f"No answer in {column} matched the expected Turkish answer texts. "
                             "Check the mapping lists at the top of survey_report.py.")

    # 4) q19 as a number: Low = 1, Medium = 2, High = 3 ("Don't know" stays empty)
    df["q19_code"] = df["q19_en"].map({"Low": 1, "Medium": 2, "High": 3})

    return df


# -- PART 4. HELPERS FOR WRITING NUMBERS ---

def p_fmt(p):
    """APA style p value: 0.043 -> .043, and very small values -> < .001"""
    if p < .001:
        return "< .001"
    return f"{p:.3f}".lstrip("0")


def r_fmt(r):
    """APA style correlation without the leading zero (0.40 -> .40), negative with a minus sign."""
    text = f"{abs(r):.2f}".lstrip("0")
    if r < 0 and text != ".00":
        return MINUS + text
    return text


def count_pct(series, order):
    """Count and percentage of every category, in the order given."""
    counts = series.value_counts().reindex(order).fillna(0).astype(int)
    percentages = (counts / series.notna().sum() * 100).round(1)
    return counts, percentages


def label_row(text, n_cols):
    """A sub-heading row inside a table: the text in the first cell, the rest empty."""
    return [text] + [""] * (n_cols - 1)


# --- PART 5. THE 7 TABLES ---

# Table 1: who the participants are -------------------------------------
def table_participants(df):
    rows = []
    blocks = [("Age group", "q1", ORD_AGE),
              ("Gender", "gender_en", [english for _, english in GENDER_MAP]),
              ("Regular exercise", "sport_en", ORD_SPORT)]

    for heading, column, order in blocks:
        rows.append(label_row(heading, 3))                  # the sub-heading
        counts, pct = count_pct(df[column], order)
        for category in order:                              # one row per category
            rows.append(["   " + category, str(counts[category]), f"{pct[category]:.1f}"])

    frame = pd.DataFrame(rows, columns=["Characteristic", "n", "%"])
    note = "The questionnaire's two oldest age bands overlapped (45-54 and 54+)."
    return TableSpec(f"Participant characteristics (N = {len(df)})", frame, note, [9, 3, 3])


# Table 2: Q4, Q19 and Q20 answers --------------------------------------
def table_categorical(df):
    rows = []
    blocks = [("Q4 Main purchase driver", "q4_en", ORD_Q4),
              ("Q19 Estimated sugar and salt level", "q19_en", ORD_Q19),
              ("Q20 Decision after seeing the back label", "q20_en", ORD_Q20)]

    for heading, column, order in blocks:
        rows.append(label_row(heading, 3))
        counts, pct = count_pct(df[column], order)
        for category in order:
            rows.append(["   " + category, str(counts[category]), f"{pct[category]:.1f}"])

    frame = pd.DataFrame(rows, columns=["Response", "n", "%"])
    title = ("Main purchase driver (Q4), estimated sugar and salt level (Q19) and reaction "
             "to the back label (Q20)")
    return TableSpec(title, frame, "", [10, 2.5, 2.5])


# Table 3: descriptive statistics of the Likert items -------------------
def table_items(df):
    rows = []
    for column, (code, statement, _) in ITEMS.items():
        x = df[column]
        rows.append([code,
                     statement,
                     f"{x.mean():.2f}",                   # mean
                     f"{x.median():.1f}",                 # median
                     f"{x.std():.2f}",                    # standard deviation
                     f"{(x <= 2).mean() * 100:.1f}",      # % who disagree (1-2)
                     f"{(x >= 4).mean() * 100:.1f}"])     # % who agree (4-5)

    frame = pd.DataFrame(rows, columns=["Item", "Statement", "M", "Mdn", "SD", "% 1-2", "% 4-5"])
    note = ("M = mean, Mdn = median, SD = standard deviation. Q9 is shown after reverse-coding, "
            "so higher scores mean more label checking.")
    return TableSpec(f"Descriptive statistics for the Likert-type items (N = {len(df)})",
                     frame, note, [1.2, 7.6, 1.2, 1.2, 1.2, 1.7, 1.7])


# Table 4: halo and scrutiny by gender, exercise and age ----------------
def table_groups(df):
    rows = []

    def add_block(heading, column, groups, test):
        """One block of the table: a heading, one row per group and a row with the p values.
        test = "mw" (Mann-Whitney, 2 groups) or "kw" (Kruskal-Wallis, 3 groups)."""
        rows.append(label_row(heading, 4))

        # the people of each group
        people = {}
        for group in groups:
            people[group] = df[df[column] == group]

        # one row per group: number of people, median halo, median scrutiny
        for group, sub in people.items():
            rows.append(["   " + group, str(len(sub)),
                         f"{sub['halo'].median():.2f}", f"{sub['scrutiny'].median():.2f}"])

        # p value of each score
        p_values = []
        for score in ["halo", "scrutiny"]:
            samples = [people[group][score].dropna() for group in groups]   # one list per group
            if test == "mw":
                p = stats.mannwhitneyu(*samples, alternative="two-sided").pvalue
            else:
                p = stats.kruskal(*samples).pvalue
            p_values.append(p)
        rows.append(["   p", "", p_fmt(p_values[0]), p_fmt(p_values[1])])

    add_block("Gender (Mann-Whitney)", "gender_en", ["Women", "Men"], "mw")
    add_block("Exercise frequency (Kruskal-Wallis)", "sport_en", ORD_SPORT, "kw")
    add_block("Age group (Kruskal-Wallis)", "age_group", ["18-24", "25-44", "45+"], "kw")

    frame = pd.DataFrame(rows, columns=["Grouping variable and group", "n", "Halo Mdn", "Scrutiny Mdn"])

    # supporting check for gender x halo: Welch t-test and Cohen's d
    women = df.loc[df["gender_en"] == "Women", "halo"].dropna()
    men = df.loc[df["gender_en"] == "Men", "halo"].dropna()

    welch_p = stats.ttest_ind(women, men, equal_var=False).pvalue

    # Cohen's d = difference of the means / pooled standard deviation
    pooled_sd = np.sqrt(((len(women) - 1) * women.var() + (len(men) - 1) * men.var())
                        / (len(women) + len(men) - 2))
    cohen_d = (women.mean() - men.mean()) / pooled_sd

    note = (f"Mdn = median. Supporting test for gender and halo: Welch t-test p = {p_fmt(welch_p)}, "
            f"Cohen's d = {cohen_d:.2f}.")
    title = "Median halo and scrutiny scores by gender, exercise frequency and age group"
    return TableSpec(title, frame, note, [7.5, 2, 3, 3])


# Table 5: correlations -------------------------------------------------
def correlations(df):
    """Spearman correlation (r) and p value of every pair, as two square tables (matrices).
    For each pair only the people who answered both questions are used."""
    k = len(CORR_VARS)
    r_matrix = np.eye(k)          # starts with 1 on the diagonal
    p_matrix = np.zeros((k, k))

    for i in range(k):
        for j in range(i):        # only the lower triangle, the upper one is a mirror image
            name_i = CORR_VARS[i][0]
            name_j = CORR_VARS[j][0]
            pair = df[[name_i, name_j]].dropna()      # drop people with an empty value
            r, p = stats.spearmanr(pair.iloc[:, 0], pair.iloc[:, 1])
            r_matrix[i, j] = r_matrix[j, i] = r
            p_matrix[i, j] = p_matrix[j, i] = p

    return r_matrix, p_matrix


def table_correlations(df):
    r_matrix, p_matrix = correlations(df)
    k = len(CORR_VARS)

    rows = []
    for i in range(k):
        row = [CORR_VARS[i][1]]                       # the row label
        for j in range(k - 1):
            if j > i:
                row.append("")                        # above the diagonal: empty
            elif j == i:
                row.append("\u2014")                  # on the diagonal: a dash
            else:
                # Bonferroni: the variables 1-5 have 10 pairs, the Q19 row has 5 pairs
                if i == 5:
                    alpha = .05 / 5
                else:
                    alpha = .05 / 10
                star = "*" if p_matrix[i, j] < alpha else ""
                row.append(r_fmt(r_matrix[i, j]) + star)
        rows.append(row)

    frame = pd.DataFrame(rows, columns=["Variable", "1", "2", "3", "4", "5"])
    note = ("Q19 pairs use only respondents who did not answer 'don't know'. * Significant after "
            "Bonferroni correction (alpha = .005 for the ten pairs among variables 1-5; alpha = .01 for "
            "the five pairs involving Q19).")
    title = ("Spearman correlations among halo, scrutiny, label checking, purchase choice, "
             "health rating and sugar-salt estimate")
    spec = TableSpec(title, frame, note, [7, 1.8, 1.8, 1.8, 1.8, 1.8])
    return spec, r_matrix


# Table 6: Q18 and halo by the Q19 estimate -----------------------------
def table_q19(df):
    rows = []
    for level in ORD_Q19:
        sub = df[df["q19_en"] == level]               # the people who gave this answer
        rows.append([level,
                     str(len(sub)),
                     f"{sub['q18'].median():.2f}", f"{sub['q18'].mean():.2f}",
                     f"{sub['halo'].median():.2f}", f"{sub['halo'].mean():.2f}"])

    frame = pd.DataFrame(rows, columns=["Estimated level", "n", "Q18 Mdn", "Q18 M", "Halo Mdn", "Halo M"])
    title = "Health rating (Q18) and halo score by estimated sugar and salt level (Q19)"
    return TableSpec(title, frame, "Mdn = median, M = mean.", [4, 1.6, 2.4, 2.4, 2.4, 2.4])


# Table 7: Q4 by exercise, with the permutation test --------------------
def _chi_square_value(x_codes, y_codes, nx, ny):
    """The chi-square value of a cross table, calculated with numpy (fast)."""
    table = np.zeros((nx, ny))                           # empty cross table
    np.add.at(table, (x_codes, y_codes), 1)              # put each person into the right cell
    row_sums = table.sum(axis=1, keepdims=True)          # row totals
    col_sums = table.sum(axis=0, keepdims=True)          # column totals
    expected = row_sums * col_sums / table.sum()         # counts expected by chance
    return float(((table - expected) ** 2 / expected).sum())


def permutation_p(x, y, n_perm=5000, seed=42):
    """Permutation p value for the chi-square value. It does not need big cell counts.
    The answers of y are shuffled many times; the p value is the share of shuffles that
    give a chi-square value as large as the real one."""
    rng = np.random.default_rng(seed)                    # fixed seed = same result every run

    x_codes, x_labels = pd.factorize(x)                  # answers -> codes 0, 1, 2 ...
    y_codes, y_labels = pd.factorize(y)
    nx, ny = len(x_labels), len(y_labels)

    observed = _chi_square_value(x_codes, y_codes, nx, ny)   # value on the real data

    hits = 0                                             # shuffles that reached the real value
    for _ in range(n_perm):
        shuffled = rng.permutation(y_codes)
        if _chi_square_value(x_codes, shuffled, nx, ny) >= observed:
            hits += 1

    return (hits + 1) / (n_perm + 1)


def table_q4_sport(df, n_perm, seed):
    valid = df[["q4_en", "sport_en"]].dropna()           # people with both answers

    # cross table: rows = Q4 answers, columns = exercise groups (fixed order)
    crosstab = pd.crosstab(valid["q4_en"], valid["sport_en"])
    crosstab = crosstab.reindex(index=ORD_Q4, columns=ORD_SPORT).fillna(0).astype(int)
    group_sizes = crosstab.sum()                         # number of people in each exercise group

    rows = []
    for answer in ORD_Q4:
        row = [answer]
        for group in ORD_SPORT:
            n = crosstab.loc[answer, group]
            pct = n / group_sizes[group] * 100
            row.append(f"{n} ({pct:.1f})")               # "count (percentage of the group)"
        rows.append(row)

    chi_p = stats.chi2_contingency(crosstab)[1]          # ordinary chi-square p value
    perm_p = permutation_p(valid["q4_en"], valid["sport_en"], n_perm, seed)

    columns = ["Main purchase driver"] + [f"{g} (n = {group_sizes[g]})" for g in ORD_SPORT]
    frame = pd.DataFrame(rows, columns=columns)
    note = f"Chi-square p = {p_fmt(chi_p)}; permutation p = {p_fmt(perm_p)} ({n_perm:,} permutations)."
    spec = TableSpec("Main purchase driver (Q4) by exercise frequency, n (% of group)",
                     frame, note, [5, 3.4, 3.4, 3.4])
    return spec, crosstab


# --- PART 6. THE 5 FIGURES ---

def _style():
    """Common look of all figures: font size, no lines on the top and right."""
    plt.rcParams.update({"font.size": 9, "axes.spines.top": False, "axes.spines.right": False})


def _save(fig, path):
    """Save a figure as a PNG (200 dpi) and close it."""
    fig.tight_layout()
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)


# Figure 1: Likert items, disagree / neutral / agree --------------------
def fig_likert(df, out):
    # for every item: short label, % of 1-2 answers, % of 4-5 answers
    summary = {}
    for column, (code, _, short_label) in ITEMS.items():
        low = (df[column] <= 2).mean() * 100
        high = (df[column] >= 4).mean() * 100
        summary[code] = (short_label, low, high)

    # items are ordered by the share of 4-5 answers
    order = sorted(summary, key=lambda code: summary[code][2])

    fig, ax = plt.subplots(figsize=(7.2, 5.0))
    for i, code in enumerate(order):
        _, low, high = summary[code]
        middle = 100 - low - high                                  # share of "3" answers
        # three bars on the same line: orange (1-2), grey (3), blue (4-5), centred on "3"
        ax.barh(i, low, left=-(middle / 2 + low), color="#D8812F", height=0.62)
        ax.barh(i, middle, left=-middle / 2, color="#BDBDBD", height=0.62)
        ax.barh(i, high, left=middle / 2, color="#2F6DB5", height=0.62)

    ax.set_yticks(range(len(order)))
    ax.set_yticklabels([f"{code}  {summary[code][0]}" for code in order])
    ax.axvline(0, color="black", lw=0.6)
    ticks = [-60, -40, -20, 0, 20, 40, 60]
    ax.set_xticks(ticks)
    ax.set_xticklabels([abs(t) for t in ticks])                    # show 60 instead of -60
    ax.set_xlabel("Percentage of respondents (%)")
    ax.legend(handles=[Patch(color="#D8812F", label="Scores 1-2"),
                       Patch(color="#BDBDBD", label="Score 3"),
                       Patch(color="#2F6DB5", label="Scores 4-5")],
              loc="upper center", bbox_to_anchor=(0.45, -0.12), frameon=False, ncol=3)

    path = out / "fig1_likert.png"
    _save(fig, path)
    caption = ("Distribution of responses to the Likert-type items, ordered by the share of "
               "scores 4-5 (Q9 reverse-coded; Q5 is a frequency item).")
    return FigureSpec(path, caption, 15)


# Figure 2: correlation heatmap -----------------------------------------
def fig_corr(r_matrix, out):
    labels = ["Halo", "Scrutiny", "Q5 checking", "Q17 choice", "Q18 rating", "Q19 sugar-salt"]
    k = len(labels)

    # the lower triangle only: rows 2-6, columns 1-5 (the diagonal is not shown)
    lower = r_matrix[1:, :-1]
    hide_upper = np.triu(np.ones_like(lower, dtype=bool), k=1)     # cells to hide

    fig, ax = plt.subplots(figsize=(6.2, 4.6))
    image = ax.imshow(np.ma.array(lower, mask=hide_upper), cmap="RdBu_r", vmin=-0.6, vmax=0.6)

    # write the correlation inside each cell (white text on dark cells)
    for i in range(k - 1):
        for j in range(i + 1):
            text_color = "white" if abs(lower[i, j]) > 0.35 else "black"
            ax.text(j, i, f"{lower[i, j]:.2f}", ha="center", va="center", fontsize=9, color=text_color)

    ax.set_xticks(range(k - 1))
    ax.set_yticks(range(k - 1))
    ax.set_xticklabels(labels[:-1], rotation=30, ha="right")
    ax.set_yticklabels(labels[1:])
    ax.spines[:].set_visible(False)
    plt.colorbar(image, fraction=0.046, pad=0.04).set_label("Spearman's rho")

    path = out / "fig2_corr.png"
    _save(fig, path)
    caption = "Spearman correlation matrix (lower triangle). Q19 coefficients exclude 'don't know' answers."
    return FigureSpec(path, caption, 12)


# Figure 3: Q18 by the Q19 estimate -------------------------------------
def fig_q18_q19(df, out):
    means = [df.loc[df["q19_en"] == level, "q18"].mean() for level in ORD_Q19]   # mean Q18 per level
    sizes = [int((df["q19_en"] == level).sum()) for level in ORD_Q19]            # people per level

    fig, ax = plt.subplots(figsize=(5.2, 3.8))
    bars = ax.bar(ORD_Q19, means, color=["#1F4E8C"] * 3 + ["#BDBDBD"], width=0.6)   # "Don't know" is grey

    # write mean and n above each bar
    for bar, mean, n in zip(bars, means, sizes):
        ax.text(bar.get_x() + bar.get_width() / 2, mean + 0.05, f"{mean:.2f}\n(n = {n})",
                ha="center", va="bottom", fontsize=8)

    ax.set_ylim(1, 5)
    ax.set_ylabel("Mean health rating of pictured product (Q18)")
    ax.set_xlabel("Estimated sugar and salt level (Q19)")

    path = out / "fig3_q18_q19.png"
    _save(fig, path)
    caption = "Mean health rating of the pictured product by estimated sugar and salt level."
    return FigureSpec(path, caption, 10)


# Figure 4: Q4 by exercise group ----------------------------------------
def fig_q4_sport(crosstab, out):
    group_sizes = crosstab.sum()
    positions = np.arange(len(ORD_Q4))        # x position of each Q4 answer
    bar_width = 0.27
    colors = ["#9E9E9E", "#6FA8DC", "#1F4E8C"]

    fig, ax = plt.subplots(figsize=(7.2, 4.0))
    for i, group in enumerate(ORD_SPORT):
        # percentage of each exercise group that gave each Q4 answer
        shares = [crosstab.loc[answer, group] / group_sizes[group] * 100 for answer in ORD_Q4]
        ax.bar(positions + (i - 1) * bar_width, shares, bar_width,
               label=f"{group} (n = {group_sizes[group]})", color=colors[i])

    # long labels are broken into two lines
    labels = []
    for answer in ORD_Q4:
        label = answer.replace(" / ", " /\n").replace("Back-of-pack ", "Back-of-pack\n")
        label = label.replace("Front-of-pack ", "Front-of-pack\n")
        labels.append(label)

    ax.set_xticks(positions)
    ax.set_xticklabels(labels, fontsize=8)
    ax.set_ylabel("Share of group (%)")
    ax.legend(frameon=False, fontsize=8)

    path = out / "fig4_q4_sport.png"
    _save(fig, path)
    caption = "Main purchase driver by exercise frequency (share of each exercise group)."
    return FigureSpec(path, caption, 14)


# Figure 5: histograms of the two scores --------------------------------
def fig_hist(df, out):
    fig, axes = plt.subplots(1, 2, figsize=(8, 3.6))
    for ax, (column, name) in zip(axes, [("halo", "Halo score"), ("scrutiny", "Scrutiny score")]):
        ax.hist(df[column].dropna(), bins=np.arange(1, 5.51, 0.5), color="#2F6DB5", edgecolor="white")
        ax.set_title(name)
        ax.set_xlabel("Score (1-5)")
        ax.set_ylabel("Respondents")

    path = out / "fig5_histograms.png"
    _save(fig, path)
    return FigureSpec(path, "Distribution of the halo and scrutiny scores.", 14)


# --- PART 7. WRITING THE WORD FILE ---

def _cell_border(cell, top=None, bottom=None):
    """Draw a line on the top and/or bottom of a table cell (APA tables only have horizontal lines).
    top / bottom = thickness of the line, or None for no line."""
    borders = OxmlElement("w:tcBorders")
    for side, thickness in (("top", top), ("bottom", bottom)):
        if thickness:
            line = OxmlElement(f"w:{side}")
            line.set(qn("w:val"), "single")
            line.set(qn("w:sz"), str(thickness))
            line.set(qn("w:color"), "000000")
            borders.append(line)
    cell._tc.get_or_add_tcPr().append(borders)


def _write(paragraph, text, size=10, bold=False, italic=False):
    """Write text into a paragraph in Times New Roman."""
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic


def write_docx(tables, figures, path):
    doc = Document()

    # page setup: A4, 2.5 cm margins, Times New Roman 11 pt
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(11)
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = section.top_margin = section.bottom_margin = Cm(2.5)

    # ---- the tables ----
    for number, spec in enumerate(tables, start=4):

        # "Table 1" (bold) and the title (italic); keep_with_next keeps them on the same page as the table
        paragraph = doc.add_paragraph()
        _write(paragraph, f"Table {number}", 11, bold=True)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.keep_with_next = True

        paragraph = doc.add_paragraph()
        _write(paragraph, spec.title, 11, italic=True)
        paragraph.paragraph_format.keep_with_next = True

        frame = spec.frame
        word_table = doc.add_table(rows=1, cols=len(frame.columns))
        word_table.autofit = False

        # header row (bold, lines above and below)
        for j, name in enumerate(frame.columns):
            cell = word_table.rows[0].cells[j]
            cell.text = ""
            _write(cell.paragraphs[0], str(name), 10, bold=True)
            _cell_border(cell, top=8, bottom=4)

        # body rows
        for i, row in enumerate(frame.itertuples(index=False)):
            cells = word_table.add_row().cells
            is_sub_heading = all(str(v) == "" for v in row[1:])   # only the first cell is filled
            for j, value in enumerate(row):
                cells[j].text = ""
                _write(cells[j].paragraphs[0], str(value), 10, italic=(is_sub_heading and j == 0))
                if i == len(frame) - 1:                           # line under the last row
                    _cell_border(cells[j], bottom=8)

        # column widths and alignment (first column and the "Statement" column left, others centred)
        for j, width in enumerate(spec.widths_cm):
            word_table.columns[j].width = Cm(width)
        for row in word_table.rows:
            for j, cell in enumerate(row.cells):
                cell.width = Cm(spec.widths_cm[j])
                align_left = (j == 0) or (frame.columns[j] == "Statement")
                for par in cell.paragraphs:
                    par.paragraph_format.space_after = Pt(0)
                    if align_left:
                        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    else:
                        par.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # the note below the table
        paragraph = doc.add_paragraph()
        if spec.note:
            _write(paragraph, "Note. ", 9, italic=True)
            _write(paragraph, spec.note, 9)
        paragraph.paragraph_format.space_after = Pt(14)

    # ---- the figures start on a new page ----
    doc.add_page_break()
    for number, figure in enumerate(figures, start=1):
        doc.add_picture(str(figure.path), width=Cm(figure.width_cm))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph = doc.add_paragraph()
        _write(paragraph, f"Figure {number}. ", 10, bold=True)
        _write(paragraph, figure.caption, 10)
        paragraph.paragraph_format.space_after = Pt(14)

    doc.save(path)


# --- PART 8. RUNNING EVERYTHING ---

def run(raw, out_dir, n_perm=5000, seed=42):
    """Run the whole pipeline on a raw table (DataFrame). Returns the path of the Word file."""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)       # create the output folder if it does not exist

    df = prepare(raw)                            # scores and English labels
    _style()                                     # common look of the figures

    # the tables (the correlation and Q4 tables also give back what the figures need)
    corr_spec, r_matrix = table_correlations(df)
    q4_spec, crosstab = table_q4_sport(df, n_perm, seed)
    tables = [table_participants(df), table_categorical(df), table_items(df), table_groups(df),
              corr_spec, table_q19(df), q4_spec]

    # the figures
    figures = [fig_likert(df, out), fig_corr(r_matrix, out), fig_q18_q19(df, out),
               fig_q4_sport(crosstab, out), fig_hist(df, out)]

    docx_path = out / "Tables_and_Figures.docx"
    write_docx(tables, figures, docx_path)
    return docx_path


def main(argv=None):
    """Command line entry: python survey_report.py data/gastdata.xlsx --out outputs"""
    parser = argparse.ArgumentParser(description="Build tables and figures for the survey analysis.")
    parser.add_argument("data", nargs="?", default="data/gastdata.xlsx",
                    help="path to the survey file (.xlsx or .csv), default: data/gastdata.xlsx")
    parser.add_argument("--out", default="outputs", help="output folder (default: outputs)")
    parser.add_argument("--sheet", default=0, help="Excel sheet name or index (default: first sheet)")
    parser.add_argument("--permutations", type=int, default=5000, help="number of shuffles for the permutation test")
    parser.add_argument("--seed", type=int, default=42, help="random seed (same seed = same p value)")
    args = parser.parse_args(argv)

    sheet = int(args.sheet) if str(args.sheet).isdigit() else args.sheet
    docx_path = run(load_data(args.data, sheet), args.out, args.permutations, args.seed)
    print(f"Done. Word file: {docx_path.resolve()}")


if __name__ == "__main__":
    main()
