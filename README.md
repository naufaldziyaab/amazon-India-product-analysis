# Amazon India Product Analysis

End to end data analytics project on 1,348 Amazon India products and 9,336 customer reviews. It covers data cleaning, exploratory analysis, review sentiment analysis, an Excel dashboard and an interactive web dashboard.

**Live dashboard:** https://naufaldziyaab.github.io/amazon-India-product-analysis/

![Excel dashboard](images/excel_dashboard.png)

## Key finding

Deeper discounts do not buy better ratings. Products discounted up to 20% average 4.17 stars while products discounted over 80% average only 3.97.

## Dataset

- 1,465 rows and 16 columns covering product, price, discount, rating, rating count and review text
- Source: add the link to where the dataset was downloaded, for example its Kaggle page

## Tools

Python (pandas, Matplotlib, vaderSentiment), SQL, Power BI, Excel, HTML, CSS and JavaScript

## Project steps

1. **Data cleaning** with `scripts/clean.py`
   - Converted prices and discounts from text to numbers
   - Removed 3 broken rows and 114 duplicate product IDs
   - Removed image links from review text and fixed double spaces in product names
   - Split the category path into main and sub category
   - Every step is logged in the `Cleaning_Log` sheet of `data/amazon_clean.xlsx`
2. **Exploratory analysis** of rating, discount and price by category, discount band and price band
3. **Sentiment analysis** with `scripts/sentiment.py`
   - Scored every review with VADER. Positive at 0.05 or more and negative at minus 0.05 or less
   - Found complaint themes with whole word keywords
4. **Excel dashboard** built with `scripts/dashboard.py`. Every figure is a live formula on the Data sheet
5. **Interactive dashboard** in `docs/` with filters by category and price, hover details and search

## Key insights and recommendations

| Insight | Evidence | Recommendation |
|---|---|---|
| Deep discounts do not win customers | Up to 20% off averages 4.17 stars versus 3.97 for over 80% off. Discount and rating correlate at -0.16 | Cap routine discounts near 40% and fix the quality or listing of products that need more than 60% off to sell |
| Broken products and after sales service drive complaints | Reviews about a product breaking are 35% negative and reviews about returns and warranty are 20% negative | Tighten supplier quality checks and make warranty and replacement steps clear on the product page |
| Review text confirms star ratings | Products rated 3.5 or below have 27% negative reviews versus 3% for products above 4.5 | Track negative review share monthly and flag products above 25% |
| Premium products satisfy more | Products over ₹20K average 4.24 stars with 31% off. Products under ₹500 average 4.07 with 55% off | Grow the mid to premium range and bundle cheap accessories instead of discounting them further |
| Office Products is small but strong | 4.31 stars with only 12% discount but just 31 products | Expand the range and treat the result with care until more products are added |

## Repository structure

```
data/       raw data and cleaned data
scripts/    Python scripts for cleaning, sentiment and the Excel dashboard
excel/      Excel dashboard
outputs/    sentiment results per product, per review and per theme
docs/       interactive web dashboard served by GitHub Pages
images/     screenshots for this README
```

## How to run

```bash
pip install -r requirements.txt
python scripts/clean.py data/amazon.xlsx data/amazon_clean.xlsx
python scripts/sentiment.py data/amazon_clean.xlsx outputs
python scripts/dashboard.py data/amazon_clean.xlsx outputs/sentiment_products.csv outputs/sentiment_themes.json excel/amazon_dashboard.xlsx
```

Open `excel/amazon_dashboard.xlsx` in Excel to see the formulas calculate.

## Limitations

- VADER is built for informal English and can misread sarcasm or mixed reviews such as good but the battery drains fast
- Reviews are split by a comma followed by a capital letter so a few reviews may be split or joined wrongly
- Complaint themes come from keywords rather than topic modelling and are indicative
- Office Products holds only 31 products so its results are less reliable
- Amazon shares one rating count across variants of a product so tables count such variants once

## Author

Naufal, Industrial Engineering student at President University
