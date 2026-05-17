# EDS_TUPM-25-1082_DelaRea

AGR-01: Evapotranspiration Rates engineering data analytics project.

This repository contains a Python pipeline that ingests smart-farming sensor data, cleans missing and duplicated records, derives estimated evapotranspiration rates, computes engineering analytics with NumPy, and generates static plots plus animated visualizations.

## Repository Structure

```text
EDS_TUPM-25-1082_DelaRea/
├── main.py
├── requirements.txt
├── README.md
├── data/
│   ├── dataset_original.csv
│   └── dataset_cleaned.csv
└── outputs/
    ├── static_01_et_histogram.png
    ├── static_02_et_by_irrigation_boxplot.png
    ├── static_03_et_vs_yield_scatter.png
    ├── static_04_correlation_heatmap.png
    ├── animated_01_et_rolling_trend.gif
    └── animated_02_monthly_et_distribution.gif
```

## Features

- Modular class-based Python code for ingestion, cleaning, analysis, visualization, and report generation.
- Robust error handling for file loading, numeric conversion, date conversion, and figure embedding.
- Automatic missing-value handling, duplicate removal, and corrupted data type correction.
- NumPy-based mean, median, standard deviation, variance, skewness, outlier detection, and correlation analysis.
- Static visualizations: histogram, boxplot, scatter plot, and correlation heatmap.
- Animated Matplotlib GIFs: chronological ET rolling trend and monthly ET distribution shift.

## How to Run

1. Install Python 3.10 or later.
2. Install the required libraries:

```bash
pip install -r requirements.txt
```

3. Run the pipeline:

```bash
python main.py
```

The script reads `data/dataset_original.csv`, writes the cleaned dataset to `data/dataset_cleaned.csv`, and saves generated plots and animation files in `outputs/`.

## Main Engineering Results

- Mean estimated ET: 7.22 mm/day
- Median estimated ET: 6.29 mm/day
- Standard deviation: 3.98 mm/day
- Variance: 15.85
- Skewness: 1.06
- IQR outliers: 18 records
- Strongest ET relationship: soil moisture, with Pearson r = 0.631

These results indicate a right-skewed field water-demand profile where most farms operate in a moderate ET range, while a smaller group experiences high evapotranspiration demand requiring closer irrigation attention.
