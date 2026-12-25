"""
Smoke test: checks that survey_report.py runs on made-up data without errors
and writes the expected files. It does not use the real survey data.

Run it from the project folder with:
    pytest
"""

import sys
from pathlib import Path

import numpy as np
import pandas as pd

# survey_report.py is one folder above tests/, so Python is told to look there too
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import survey_report  # noqa: E402  (the file we are testing)


def make_fake_survey(n=122, seed=1):
    """Make a made-up survey table that looks like the real one (same columns and answer texts).
    The seed is fixed, so the same table is made every time."""
    rng = np.random.default_rng(seed)
    df = pd.DataFrame({"ID": range(1, n + 1)})

    # categorical questions: pick answers at random; p = the chance of each answer
    df["q1"] = rng.choice(["18-24", "25-34", "35-44", "45-54", "54+"], n, p=[.6, .07, .09, .19, .05])
    df["q2"] = rng.choice(["Kadın", "Erkek", "Belirtmek istemiyorum"], n, p=[.64, .35, .01])
    df["q3"] = rng.choice(["Hayır, düzenli yapmıyorum", "Evet, haftada 1-2 gün",
                           "Evet, haftada 3 gün ve üzeri"], n, p=[.66, .16, .18])
    df["q4"] = rng.choice(["Lezzet / Önceki deneyim", "Fiyat / İndirim", "Marka bilinirliği",
                           "Arka yüzdeki besin değerleri tablosu", "Ön yüzdeki beslenme iddiaları"], n)

    # likert questions q5 ... q18: random whole numbers from 1 to 5
    for i in range(5, 19):
        df[f"q{i}"] = rng.integers(1, 6, n)

    df["q19"] = rng.choice(["Düşüktür", "Orta Seviyededir", "Yüksektir", "Fikrim yok"], n)
    df["q20"] = rng.choice(["Kesinlikle satın almam", "Tereddüt ederim", "Kararım değişmez",
                            "Zaten bu değerleri tahmin ediyordum"], n)
    return df


# Test 1: does the whole process run and create the Word file and the 5 figures?
def test_pipeline_creates_outputs(tmp_path):
    # tmp_path is a temporary folder made by pytest; it is deleted after the test
    # n_perm=200 (instead of 5000) shuffles keeps the test fast
    docx_path = survey_report.run(make_fake_survey(), tmp_path, n_perm=200)

    assert docx_path.exists()   # the Word file was created
    for name in ["fig1_likert", "fig2_corr", "fig3_q18_q19", "fig4_q4_sport", "fig5_histograms"]:
        assert (tmp_path / f"{name}.png").exists()   # every figure was created


# Test 2: if a column is missing, does the code stop with a clear error message?
def test_missing_columns_raise_clear_error():
    bad = make_fake_survey().drop(columns=["q7"])   # remove the column q7 on purpose

    try:
        survey_report.prepare(bad)
    except ValueError as err:
        assert "q7" in str(err)   # the message must name the missing column
    else:
        # no error at all means the check does not work, so the test fails
        raise AssertionError("expected ValueError")


# Test 3: are the reverse coding and the scores correct?
def test_reverse_coding_and_scores():
    prepared = survey_report.prepare(make_fake_survey())

    # q9 + reversed q9 must be 6 in every row (1<->5, 2<->4, 3<->3)
    assert ((prepared["q9"] + prepared["q9_r"]) == 6).all()

    # the halo score is a mean of 1-5 answers, so it must stay between 1 and 5
    assert prepared["halo"].between(1, 5).all()
