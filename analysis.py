#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Step by step analysis of the protein claim survey (health halo vs ingredient checking).

The survey answers in the data file are in Turkish, so the answer texts below are Turkish.
"""

#%% 0. imports and settings

import warnings

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy import stats

warnings.filterwarnings("ignore")   # hide warning messages so the output stays short

DATA_PATH = "data/gastdata.xlsx"
CLEAN_PATH = "data/gastdata_clean.xlsx"


#%% 1. import the file

df = pd.read_excel(DATA_PATH)

# the shape of the file
print(df.shape)
print(df.columns.tolist())


#%% 2. evaluating the questions

# 2.1. ordinal questions
print(df["q1"].value_counts())
print(df["q3"].value_counts())
print(df["q19"].value_counts())

# the answers were given an order, so the coding is easier.
# q1 age question, from 1 to 5
df["q1_code"] = df["q1"].map({"18-24": 1, "25-34": 2, "35-44": 3, "45-54": 4, "54+": 5})

# q3, physical activity, from 0 to 2
df["q3_code"] = df["q3"].map({
    "Hayır, düzenli yapmıyorum": 0,
    "Evet, haftada 1-2 gün": 1,
    "Evet, haftada 3 gün ve üzeri": 2})

# q19, sugar/salt estimate, from 1 to 3
df["q19_code"] = df["q19"].map({"Düşüktür": 1, "Orta Seviyededir": 2, "Yüksektir": 3})
df["q19_dont_know"] = (df["q19"] == "Fikrim yok").astype(int)

print(df[["q1_code", "q3_code", "q19_code"]].isna().sum())   # "don't know" was set to NA
print(df["q19_dont_know"].sum())


# 2.2. likert questions

# the columns were checked for broken values.
likert_cols = [f"q{i}" for i in range(5, 19)]   # q5, q6, ... q18

print(df[likert_cols].dtypes)       # numbers or text?
print(df[likert_cols].isna().sum()) # how many are empty?
print(df[likert_cols].min())        # smallest values
print(df[likert_cols].max())        # largest values

# the direction of q9 was reversed: 5 used to mean the lowest level of checking.
df["q9_r"] = 6 - df["q9"]

print(df[["q9", "q9_r"]].head(10))
print((df["q9"] + df["q9_r"]).unique())   # should print only 6


#%% 3. calculating the group scores

# 3.1. halo: q6, q7, q8, q11
# these questions link the protein claim with health. they are collected under the halo column.
# 3.2. critical: q9_r, q12, q14, q15
# these questions cover being more sceptical and checking the label.

df["halo"] = df[["q6", "q7", "q8", "q11"]].mean(axis=1)
df["critical"] = df[["q9_r", "q12", "q14", "q15"]].mean(axis=1)

print(df[["halo", "critical"]].describe())

# q13 (I expect a high protein product to be more expensive) vs q16 (I can pay more for a high-protein product):
# the correlation between them is checked against the 0.30 threshold.
# someone who expects a higher price is not necessarily willing to pay the difference.
# if the correlation is low, they are reported separately.
print(df[["q13", "q16"]].corr(method="spearman"))


#%% 4. do the questions of each group belong together? (Cronbach's alpha)

# the point is to decide whether the questions should be grouped or reported one by one.
# if alpha is low, the questions are reported separately.
# 0.70+ : the group can be used as a single score, 0.60-0.70 : acceptable if a note is added,
# below 0.60 : report them separately, the questions do not work together.

# a low alpha can also be caused by a single question. so each question was dropped in turn
# to see whether it affects the alpha value.

def cronbach(d):
    d = d.dropna()
    k = d.shape[1]
    return k / (k - 1) * (1 - d.var(ddof=1).sum() / d.sum(axis=1).var(ddof=1))

groups = {
    "halo": ["q6", "q7", "q8", "q11"],
    "critical": ["q9_r", "q12", "q14", "q15"],
}

for name, items in groups.items():
    print("\n===", name, "===")
    print("Alpha:", round(cronbach(df[items]), 3))
    for m in items:
        remaining = [x for x in items if x != m]
        print(f"  alpha if {m} is dropped:", round(cronbach(df[remaining]), 3))

# the halo group is interpreted together. each question of the critical group is reported
# separately, except q12 and q14, which are combined into the scrutiny score.
print(df[["q5", "q9_r", "q12", "q14", "q15"]].corr(method="spearman").round(2))

# the scrutiny score that was created.
df["scrutiny"] = df[["q12", "q14"]].mean(axis=1)

print(df[["halo", "scrutiny"]].describe().round(2))
print(df[["halo", "scrutiny"]].corr(method="spearman").round(2))

# The four-item "critical" score is kept above only as a record of the process.
# It was not used in the analysis because its Cronbach's alpha was too low;
# the two items q12 and q14 were combined because they are significantly related.


#%% 5. summary of the variables

# analysis for the ordinal and categorical questions. n is the number of people who ticked that option, % is the share of that option.
for s in ["q1", "q2", "q3", "q4", "q19", "q20"]:
    n = df[s].value_counts()   # how many people
    y = (df[s].value_counts(normalize=True) * 100).round(1)   # percentage
    print("\n", s)
    print(pd.concat([n, y], axis=1, keys=["n", "%"]))   # table

# analysis for the likert-scored questions.
scores = ["q5", "q6", "q7", "q8", "q9_r", "q10", "q11", "q12",
          "q13", "q14", "q15", "q16", "q17", "q18"]

summary = pd.DataFrame({
    "mean":   df[scores].mean(),
    "median": df[scores].median(),
    "sd":     df[scores].std(),
    "%1-2":   (df[scores] <= 2).mean() * 100,   # share of those who disagree
    "%4-5":   (df[scores] >= 4).mean() * 100,   # share of those who agree
}).round(2)

print(summary)


#%% 6. grouping variables: age and gender

# age was reduced to 3 groups to make the analysis more meaningful. small groups were merged this way.
age_map = {"18-24": "18-24",
           "25-34": "25-44", "35-44": "25-44",
           "45-54": "45+",   "54+": "45+"}
df["age_group"] = df["q1"].map(age_map)

# gender stays as women and men; "prefer not to say" was updated to NaN.
df["gender"] = df["q2"].where(df["q2"].isin(["Kadın", "Erkek"]))

# the new groups were checked.
print(df["age_group"].value_counts())
print(df["gender"].value_counts())
print(df["q3"].value_counts())


#%% 7. deciding which tests to use (distribution of the scores)

# checks were made for the two group scores, one after the other.
for p in ["halo", "scrutiny"]:

    # Shapiro-Wilk: does the data fit a normal distribution?
    w, p_value = stats.shapiro(df[p])

    # skewness: close to 0 means symmetric, large means piled up on one side
    skewness = df[p].skew()

    print(p, "| Shapiro p =", round(p_value, 4), "| skewness =", round(skewness, 2))

# histograms were drawn.
fig, ax = plt.subplots(1, 2, figsize=(10, 4))
ax[0].hist(df["halo"], bins=9)
ax[0].set_title("halo")
ax[1].hist(df["scrutiny"], bins=8)
ax[1].set_title("scrutiny")
plt.show()

# Decision (made before looking at any group result):
# even if one score looks close to normal, it can be near the cutoff of the normality test.
# also, likert scores are ordinal, so all group comparisons use rank based tests
# (Mann-Whitney, Kruskal-Wallis, Spearman). this is more consistent.
# parametric tests are used only as a supporting check for the halo score (next section).


#%% 8. group comparisons: is the halo / scrutiny score different by gender, exercise and age?

# the two scores we will compare
score_names = ["halo", "scrutiny"]

# --- 1) Gender: 2 groups -> Mann-Whitney test ---
print("=== GENDER ===")
for p in score_names:
    women = df.loc[df["gender"] == "Kadın", p]   # only the women's scores
    men = df.loc[df["gender"] == "Erkek", p]     # only the men's scores
    u, p_value = stats.mannwhitneyu(women, men, alternative="two-sided")
    print(p, "| Women median:", women.median(),
          "| Men median:", men.median(),
          "| p =", round(p_value, 4))

# --- 2) comparisons with 3 groups -> Kruskal-Wallis test ---
def run_kruskal(group_column):
    print("\n===", group_column, "===")
    for p in score_names:
        # collect the scores of each group as a separate list
        groups = [g[p].dropna().values for _, g in df.groupby(group_column)]
        h, p_value = stats.kruskal(*groups)
        print(p, "| p =", round(p_value, 4))
        # show the median and mean score of each group
        print(df.groupby(group_column)[p].agg(["median", "mean", "count"]).round(2))

run_kruskal("q3")          # exercise: 3 groups
run_kruskal("age_group")   # age: 3 groups


#%% 8b. supporting check for halo: parametric tests

# Gender: t-test (the parametric counterpart of Mann-Whitney)
women = df.loc[df["gender"] == "Kadın", "halo"]
men = df.loc[df["gender"] == "Erkek", "halo"]
t, p = stats.ttest_ind(women, men)   # do the two groups have different means?
print("Gender | t-test p =", round(p, 4))

# Exercise and age: one-way ANOVA (the parametric counterpart of Kruskal-Wallis)
for column in ["q3", "age_group"]:
    groups = [g["halo"].values for _, g in df.groupby(column)]  # the scores of each group
    f, p = stats.f_oneway(*groups)                              # do the group means differ?
    print(column, "| ANOVA p =", round(p, 4))


#%% 8c. supporting check for halo: Welch t-test and effect size (gender)

# halo scores of women and men
women = df.loc[df["gender"] == "Kadın", "halo"]
men = df.loc[df["gender"] == "Erkek", "halo"]

# Welch t-test: equal_var=False because the groups have different sizes
t, p = stats.ttest_ind(women, men, equal_var=False)
print("Welch t-test p =", round(p, 4))

# means of the two groups and their difference
print("Women mean:", round(women.mean(), 2))
print("Men mean:", round(men.mean(), 2))
print("Difference:", round(women.mean() - men.mean(), 2))

# Cohen d: shows the size of the difference on a standard scale
# (the mean difference divided by the pooled standard deviation of the two groups)
n1, n2 = len(women), len(men)
pooled_sd = np.sqrt(((n1 - 1) * women.var() + (n2 - 1) * men.var()) / (n1 + n2 - 2))
d = (women.mean() - men.mean()) / pooled_sd
print("Cohen d:", round(d, 2))


#%% 9. correlations

# the 5 variables whose relationships we will look at
# halo: protein halo, scrutiny: claim scrutiny, q5: how often the back label is read,
# q17: choosing the protein product among two similar ones, q18: health rating of the granola
variables = ["halo", "scrutiny", "q5", "q17", "q18"]

# we will collect the results here (an empty list at first)
results = []

# pair each variable with those that come after it in the list
# (so every pair is tested only once)
for i in range(len(variables)):
    for j in range(i + 1, len(variables)):
        a = variables[i]   # first variable of the pair
        b = variables[j]   # second variable of the pair

        # Spearman correlation: r = strength and direction of the relationship, p = probability of it being chance
        r, p = stats.spearmanr(df[a], df[b])

        # add the result to the list (rounding r and p)
        results.append({"variable 1": a, "variable 2": b,
                        "r": round(r, 2), "p": round(p, 4)})

# turn the list into a table and sort it so the strongest relationship is at the top
table = pd.DataFrame(results)
table = table.sort_values("r", key=abs, ascending=False)

print(table.to_string(index=False))


#%% 10. chi-square for categorical questions (q4 and q20)

# our categorical questions and the demographic variables we compare them with
categorical = ["q4", "q20"]
demographic = ["gender", "q3", "age_group"]

for k in categorical:
    for d in demographic:

        # cross table: rows are the answers of one question, columns are the groups of the other
        table = pd.crosstab(df[k], df[d])

        # chi-square test: are the two questions independent of each other?
        # chi2: test value, p: probability of it being chance, expected: counts expected by chance
        chi2, p, dof, expected = stats.chi2_contingency(table)

        # share of cells whose expected count is below 5 (for the reliability of the test)
        small_share = (expected < 5).mean() * 100

        print(f"{k} x {d} | p = {p:.4f} | share of cells with expected count < 5 = %{small_share:.0f}")


#%% 11. permutation test (when many chi-square cells are small)

# if the number of small chi-square cells is high, the chi-square p value cannot be trusted.
# instead of merging categories, a permutation test is run:
# the answers are shuffled many times to see how often chance alone gives a result as strong as the real one.

# fix the random number generator (so you get the same result every time you run it)
rng = np.random.default_rng(42)

# function that calculates the chi-square value (numpy instead of pandas, faster)
def chi_square(x_code, y_code, nx, ny):
    table = np.zeros((nx, ny))                          # empty cross table
    np.add.at(table, (x_code, y_code), 1)               # count each person into the right cell
    row_sums = table.sum(axis=1, keepdims=True)         # row totals
    col_sums = table.sum(axis=0, keepdims=True)         # column totals
    expected = row_sums * col_sums / table.sum()        # counts expected by chance
    return ((table - expected) ** 2 / expected).sum()   # chi-square value

# function that calculates the permutation p value
def permutation_p(x, y, repeats=5000):
    x_code, x_labels = pd.factorize(x)    # turn the answers into codes 0,1,2...
    y_code, y_labels = pd.factorize(y)
    nx, ny = len(x_labels), len(y_labels) # how many categories there are

    observed = chi_square(x_code, y_code, nx, ny)   # chi-square value on the real data

    count = 0                                       # number of fake values that reached the real one
    for _ in range(repeats):
        shuffled = rng.permutation(y_code)          # shuffle y randomly
        if chi_square(x_code, shuffled, nx, ny) >= observed:
            count += 1
    return (count + 1) / (repeats + 1)              # p value

# run the four tests that could not be trusted, print only 4 lines
for k, d in [("q4", "q3"), ("q4", "age_group"), ("q20", "q3"), ("q20", "age_group")]:
    print(f"{k} x {d} | permutation p = {permutation_p(df[k], df[d]):.4f}")


#%% 12. looking closer at q4 x exercise

# percentage of answers in each exercise group (column); each column adds up to 100%
print((pd.crosstab(df["q4"], df["q3"], normalize="columns") * 100).round(0))

# printing the table in full:
# turn the long answer texts into short labels (only for this table, df is not touched)
q4_short = df["q4"].map({
    "Lezzet / Önceki deneyim": "Taste",
    "Fiyat / İndirim": "Price",
    "Marka bilinirliği": "Brand",
    "Ön yüzdeki beslenme iddiaları (\"Yüksek Protein\", \"Şekersiz\", \"Lif Kaynağı\" vb.)": "Front of pack",
    "Arka yüzdeki besin değerleri tablosu ve içindekiler listesi": "Back of pack"
})

# shorten the exercise groups too
exercise_short = df["q3"].map({
    "Hayır, düzenli yapmıyorum": "No exercise",
    "Evet, haftada 1-2 gün": "1-2 days",
    "Evet, haftada 3 gün ve üzeri": "3+ days"
})

# if no label matched it becomes NaN; check how many are empty (should be 0)
print("Missing:", q4_short.isna().sum(), exercise_short.isna().sum())

# percentage of answers in each exercise group (column)
table = (pd.crosstab(q4_short, exercise_short, normalize="columns") * 100).round(0)
print(table.to_string())

# the same cross table, this time as the number of people instead of percentages
print(pd.crosstab(q4_short, exercise_short).to_string())


#%% 13. q19: estimated sugar and salt level

# q19_code: 1 = Low, 2 = Medium, 3 = High ("Don't know" answers are empty/NaN)
# we will look at its relationship with these variables
targets = ["halo", "scrutiny", "q5", "q17", "q18"]

for h in targets:
    # keep only people who have a value in both columns (those who said "Don't know" are left out)
    pair = df[["q19_code", h]].dropna()

    # Spearman: as the sugar-salt estimate goes up, does this variable go up/down too?
    r, p = stats.spearmanr(pair["q19_code"], pair[h])

    print(f"q19_code - {h}: r = {r:.2f}, p = {p:.4f}, n = {len(pair)}")

# median, mean and number of people for q18 and halo in each q19 group (including "Don't know")
print(df.groupby("q19")[["q18", "halo"]].agg(["median", "mean", "count"]).round(2))


#%% 14. age as an ordinal variable (without grouping into 3 groups)

# q1_code: ordinal code of the age group (1 = 18-24, ... 5 = 54+)
# we check whether these scores go up or down as age increases
for h in ["halo", "scrutiny"]:

    # Spearman: r = strength and direction of the relationship, p = probability of it being chance
    r, p = stats.spearmanr(df["q1_code"], df[h])

    print(f"q1_code - {h}: r = {r:.2f}, p = {p:.4f}")


#%% 15. single likert items by group, with multiple-comparison correction

# the 8 single items we will compare
items = ["q5", "q9_r", "q10", "q13", "q15", "q16", "q17", "q18"]

# grouping variables and the names they will have in the thesis
groups = {"gender": "Gender", "q3": "Exercise", "age_group": "Age"}

result = []   # we will collect the results here

for g, name in groups.items():
    for m in items:
        # collect the scores of each group as a separate list (drop empty values)
        parts = [x[m].dropna().values for _, x in df.groupby(g)]

        if len(parts) == 2:
            # Mann-Whitney if there are 2 groups
            _, p = stats.mannwhitneyu(*parts, alternative="two-sided")
        else:
            # Kruskal-Wallis if there are 3 groups
            _, p = stats.kruskal(*parts)

        result.append({"group": name, "item": m, "p": p})

# sort by p value from smallest to largest
table = pd.DataFrame(result).sort_values("p").reset_index(drop=True)
n_tests = len(table)                # total number of tests
rank = np.arange(1, n_tests + 1)    # rank numbers: 1, 2, 3, ... n_tests

# --- Holm correction (strict) ---
# multiply the p value at rank i by (number of tests - i + 1)
holm = (n_tests - rank + 1) * table["p"]
# keep the corrected values from decreasing (carry the maximum forward), at most 1
table["p_holm"] = np.minimum(np.maximum.accumulate(holm), 1)

# --- Benjamini-Hochberg correction (flexible) ---
# multiply the p value at rank i by (number of tests / rank)
bh = table["p"] * n_tests / rank
# carry the smallest value from the end to the start (so corrected values stay consistent), at most 1
table["p_bh"] = np.minimum(np.minimum.accumulate(bh[::-1])[::-1], 1)

# show the 8 smallest p values (so the output stays short)
print(table.head(8).round(4).to_string(index=False))
print("Total number of tests:", n_tests)


#%% 16. save the clean data

df.to_excel(CLEAN_PATH, index=False)
