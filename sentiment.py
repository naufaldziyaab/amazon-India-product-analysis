"""Sentiment analysis of Amazon India product reviews with VADER.
Input  amazon_clean.xlsx sheet Clean_Data
Output sentiment_products.csv per product and sentiment_reviews.csv per review
"""
import re, sys
import pandas as pd
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer

src, outdir = sys.argv[1], sys.argv[2]
d = pd.read_excel(src, sheet_name='Clean_Data')
an = SentimentIntensityAnalyzer()

def split_reviews(text):
    text = re.sub(r'https?://\S+', ' ', str(text))
    parts = re.split(r',(?=[A-Z])', text)  # reviews from different buyers are separated by a comma followed by a capital letter
    return [p.strip() for p in parts if len(p.strip()) > 3]

rows = []
for _, r in d.iterrows():
    for t in split_reviews(r.review_content):
        c = an.polarity_scores(t)['compound']
        rows.append({'product_id': r.product_id, 'main_category': r.main_category, 'review': t, 'compound': c,
                     'label': 'positive' if c >= 0.05 else ('negative' if c <= -0.05 else 'neutral')})
rv = pd.DataFrame(rows)
agg = rv.groupby('product_id').agg(n_reviews=('compound', 'size'), avg_sentiment=('compound', 'mean'),
                                   pct_positive=('label', lambda s: (s == 'positive').mean()),
                                   pct_negative=('label', lambda s: (s == 'negative').mean())).reset_index()
pr = d[['product_id', 'product_name', 'main_category', 'sub_category', 'rating', 'rating_count', 'discount_percentage', 'discounted_price']].merge(agg, on='product_id', how='left')
pr.to_csv(f'{outdir}/sentiment_products.csv', index=False)
rv.to_csv(f'{outdir}/sentiment_reviews.csv', index=False)
print(len(rv), 'reviews', rv.label.value_counts(normalize=True).round(3).to_dict())

# Complaint themes found by keyword in every review
import json
THEMES = {  # whole word patterns so that plastic photo heater and benefit are not counted
    'Broken or stopped working': r'\b(?:stopped working|not working|broke|broken|damaged?|defect\w*|dead)\b',
    'Returns and warranty': r'\b(?:return\w*|replace\w*|refund\w*|service|warranty)\b',
    'Delivery and packaging': r'\b(?:deliver\w*|packag\w*|shipping)\b',
    'Durability': r'\b(?:durab\w*|lasts|lasting|lasted|\d*\s?months?)\b',
    'Quality': r'\bqualit\w*',
    'Heating': r'\b(?:heat|heats|heating|heated|overheat\w*|hot|warm\w*)\b',
    'Battery and charging': r'\b(?:batter\w*|charg\w*|recharg\w*)',
    'Sound': r'\b(?:sound|audio|bass|volume)\b',
    'Size and fit': r'\b(?:size|fit|fits|fitting|fitted|length|short|small)\b',
    'Price and value': r'\b(?:price|value for money|worth|expensive|cheap)\b',
}
low = rv.review.str.lower()
asp = []
for name, pattern in THEMES.items():
    m = low.str.contains(pattern)
    asp.append({'theme': name, 'n_reviews': int(m.sum()),
                'pct_negative': float((rv[m].label == 'negative').mean()),
                'share_of_complaints': float(m[rv.label == 'negative'].mean())})
asp.sort(key=lambda a: -a['pct_negative'])
code = open(__file__).read()
meta = [{'label': 'sentiment.py', 'value': code, 'type': 'code', 'lang': 'python'},
        {'label': 'Input', 'value': 'amazon_clean.xlsx sheet Clean_Data column review_content'},
        {'label': 'Model', 'value': 'VADER from the vaderSentiment package. Positive when compound is 0.05 or more and negative when it is -0.05 or less'}]
recs = pr.where(pr.notna(), None).to_dict('records')
json.dump({'rows': recs, 'meta': meta}, open(f'{outdir}/sentiment_products.json', 'w'), ensure_ascii=False)
json.dump({'rows': asp, 'meta': meta}, open(f'{outdir}/sentiment_themes.json', 'w'), ensure_ascii=False)
print(pd.DataFrame(asp).round(3).to_string())
