# Protein-claim survey: Analysis, tables and figures

Code that turns the cleaned survey data into the tables and figures of the Results section
of a study on **An analysis of consumer awareness regarding high-protein labeled packaging and actual ingredients**. The study asks who is
susceptible to the halo and who habitually checks the ingredients list and nutrition table.

The repository has two parts that give the same numbers:

| File | Purpose |
|---|---|
| `analysis.py` | The analysis itself, written step by step in the order it was done (data coding, reliability, group tests, correlations, chi-square and permutation tests, multiple-testing correction). Run it cell by cell in Spyder (`#%%` cells) or top to bottom.   |
| `survey_report.py` | A helper that rebuilds the same results as 7 APA-style tables and 5 figures in one Word file with one command. |

Both files read the survey file data/gastdata.xlsx

## What `survey_report.py` computes

| Output | Content |
|---|---|
| Table 4-5 | Sample characteristics; purchase driver (Q4), sugar-salt estimate (Q19), reaction to the back label (Q20) |
| Table 6 | Item statistics (M, Mdn, SD, % scoring 1-2 and 4-5) |
| Table 7 | Halo and scrutiny scores by gender, exercise frequency and age group |
| Table 8 | Spearman correlations (Bonferroni-marked) |
| Table 9 | Health rating and halo score by estimated sugar and salt level |
| Table 10 | Main purchase driver by exercise frequency, chi-square and permutation p |
| Figures 1-5 | Likert response chart, correlation matrix, Q18 by Q19, Q4 by exercise, score histograms |

**Scores**

- *Health halo* = mean of Q6, Q7, Q8, Q11
- *Claim scrutiny* = mean of Q12, Q14
- Q9 is reverse-coded (`6 - Q9`) and analysed as a single item

**Tests:** Mann-Whitney U (2 groups), Kruskal-Wallis (3 groups), Spearman's rho, chi-square with a
permutation p value for small cells, Welch t-test and Cohen's d as a supporting check for gender x halo.

## Installation

```bash
git clone https://github.com/NursedaTusun/health-halo-effect.git
cd health-halo-effect

# with conda
conda create -n survey python=3.11
conda activate survey
pip install -r requirements.txt

# or with plain pip
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

## Usage

Spyder working directory should be project folder. 

Put your data file in `data/` (this folder is git-ignored).

`analysis.py` reads `data/gastdata.xlsx` (columns `ID`, `q1`...`q20`) and writes `data/gastdata_clean.xlsx` at the end.

**Step-by-step analysis** (Spyder, or `python analysis.py` from the project folder):

```bash
python analysis.py
```

**Tables and figures as a Word file:**

```bash
python survey_report.py data/gast_data.xlsx --out outputs
```

Options:

| Option | Meaning |
|---|---|
| `--out` | output folder (default `outputs`) |
| `--sheet` | Excel sheet name or index (default: first sheet) |
| `--permutations` | number of permutations for the chi-square test (default 5000) |
| `--seed` | random seed, so the permutation p value is reproducible (default 42) |

CSV files work too (the separator `,` or `;` is detected automatically).

### From Spyder or Jupyter

```python
from survey_report import run
run(df, "outputs")      # df = your survey DataFrame
```

## Expected input

One row per respondent (consent already checked, non-consenting rows removed), with these columns:

| Column | Content | Values |
|---|---|---|
| `ID` | respondent number (optional) | any |
| `q1` | age band | `18-24`, `25-34`, `35-44`, `45-54`, `54+` |
| `q2` | gender | `Kadın`, `Erkek`, `Belirtmek istemiyorum` |
| `q3` | regular exercise | `Hayır, düzenli yapmıyorum`, `Evet, haftada 1-2 gün`, `Evet, haftada 3 gün ve üzeri` |
| `q4` | main purchase driver | `Lezzet / Önceki deneyim`, `Fiyat / İndirim`, `Marka bilinirliği`, `Ön yüzdeki beslenme iddiaları ...`, `Arka yüzdeki besin değerleri tablosu ...` |
| `q5` - `q18` | frequency, attitude items and health rating | numbers 1-5 |
| `q19` | estimated sugar and salt level | `Düşüktür`, `Orta Seviyededir`, `Yüksektir`, `Fikrim yok` |
| `q20` | reaction to the back label | `Kesinlikle satın almam ...`, `Tereddüt ederim ...`, `Kararım değişmez ...`, `Zaten bu değerleri tahmin ediyordum` |

Answers are matched by the beginning of the text and translated into English table labels.
| Answer starts with | Label in the tables |
|---|---|
| `Kadın` / `Erkek` / `Belirtmek` | Women / Men / Prefer not to say |
| `Hayır` / `Evet, haftada 1-2` / `Evet, haftada 3` | No regular exercise / 1-2 days per week / 3+ days per week |
| `Lezzet` / `Fiyat` / `Marka` / `Arka` / `Ön` | Taste / Price / Brand / Back-of-pack table / Front-of-pack claims |
| `Düşük` / `Orta` / `Yüksek` / `Fikrim` | Low / Medium / High / Don't know |
| `Kesinlikle` / `Tereddüt` / `Kararım` / `Zaten` | Would not buy / Would hesitate / Decision unchanged / Already expected |

If your wording differs, edit the mapping lists at the top of `survey_report.py`
(`GENDER_MAP`, `SPORT_MAP`, `Q4_MAP`, `Q19_MAP`, `Q20_MAP`). Item statements shown in Table 3 are
in the `ITEMS` dictionary.

If a required column is missing, the script stops with a message that names it.

## Privacy

The survey data is not part of this repository. Do not upload it, even without names.
The folders `data/` and `outputs/` and all spreadsheet and CSV files are listed in `.gitignore`.

## Tests

```bash
pytest
```

The tests run the pipeline on randomly generated data (no real data needed).

## Project structure

```
protein-claim-survey/
├── analysis.py           # step-by-step analysis (run cell by cell or top to bottom)
├── survey_report.py      # tables, figures and the Word writer
├── tests/test_smoke.py   # smoke tests on synthetic data
├── requirements.txt
├── .gitignore
└── README.md
```

## Citation

If you use this code, please cite it. On GitHub, use the **Cite this repository** button
(it reads `CITATION.cff`), or cite it as:

> Tusun, N. (2026). *Protein-claim survey: Analysis, tables and figures* (Version 1.0) [Computer software]. https://github.com/NursedaTusun/health_halo_effect.git

## Notes

- Results describe associations in a convenience sample. They should not be generalised to a wider population.
- Released under the MIT License, see LICENSE. 
