# Ivy Data Visualization & Storytelling Case Competition 2026

Data storytelling project built around **"The Hidden Hungry"** — food-insecure households who receive no formal assistance (no SNAP, no food pantry). The analysis uses USDA FoodAPS data to quantify the gap and recommend where outreach should focus.

## What’s in this repo

| Path | Description |
|------|-------------|
| `notebooks/01_eda.ipynb` | Exploratory data analysis: cleaning, summary stats, and all charts used in the narrative |
| `slides/build_deck.py` | Builds the PowerPoint deck: loads data, generates chart PNGs, assembles 13 slides |
| `slides/slide_scripts.md` | Presenter scripts and key data points for each slide |
| `slides/assets/` | Chart PNGs produced by `build_deck.py` (and any extra assets) |
| `data/raw/` | `Case_dataset.csv` (FoodAPS) and `Case_data_dictionary.csv` |

## Setup

1. **Clone and enter the project**
   ```bash
   cd isu-storytelling
   ```

2. **Create and use a virtual environment**
   ```bash
   python -m venv venv
   source venv/bin/activate   # Windows: venv\Scripts\activate
   ```

3. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

## Build the slide deck

From the project root (with `venv` activated):

```bash
python slides/build_deck.py
```

- Reads `data/raw/Case_dataset.csv`
- Writes chart images to `slides/assets/*.png`
- Writes **`slides/Team_XX_IvyCompetition.pptx`** (13 slides: title, 11 content, 1 appendix)

## Data

- **Source:** USDA FoodAPS household survey (case competition dataset).
- **File:** `data/raw/Case_dataset.csv` (4,826 households).
- **Key definitions:**
  - **Food insecure:** `food_insecure_flag_adult == 1`
  - **Hidden Hungry:** food insecure, no SNAP (`snap_any == 0`), no food pantry (`foodpantry == 0`) — **54%** of food-insecure households in this sample.

## Slide deck at a glance

1. Title — The Hidden Hungry  
2. Hook — 1 in 4 Midwest households food insecure  
3. Context — Poverty (and vehicle, children) as predictors  
4. Climax — 54% of food-insecure households get no assistance  
5. Stacked view — Gap by assistance status  
6. Profile — Hidden Hungry vs Assisted (employed, poverty ratio, children, vehicle)  
7. Working but hungry — Employment × SNAP among insecure  
8. SNAP by poverty band — Coverage drops above the poverty line  
9. Regional distribution — Hidden Hungry across regions  
10. Compound risk — Heatmap (children × employment × vehicle)  
11. Where MHRC should focus — Primary/secondary targets and actions  
12. Call to action — Three concrete steps + limitations  
13. Appendix — Correlation bar chart (Q&A)

## Requirements

- Python 3.10+
- See `requirements.txt`: `pandas`, `numpy`, `matplotlib`, `seaborn`, `scipy`, `jupyter`, `python-pptx`

## License

For use in the Ivy Data Visualization & Storytelling Case Competition 2026.
