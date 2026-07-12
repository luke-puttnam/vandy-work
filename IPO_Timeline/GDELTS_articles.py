import requests
import pandas as pd
import time
from filings import companies
import re
import random
import math


GDELT = "https://api.gdeltproject.org/api/v2/doc/doc"
HEADERS = {"User-Agent": "Luke Puttnam Vanderbilt Research lputtnam@gmail.com"}
# IPO_TERMS = ('(IPO OR "go public" OR "going public" OR "initial public offering" '
#              'OR "public offering" OR "confidentially filed")')
throttled_companies = []

SIGNALS = ["IPO", "public", "listing"]

ANCHOR_OVERRIDES = {"Vox Media, Inc.": "Vox Media",
                    "Space Exploration Technologies Corp.": "Space X",
                    "Credit Sesame, Inc.": "Credit Sesame",
                    "Code42 Software, Inc.": "Code42 Software"}
STOP = {"inc", "corp", "corporation", "ltd", "llc", "co", "holdings",
        "group", "plc", "company", "technologies", "the"}


BATCH_SIZE = 20
def short_name(name):
    return re.sub(r",?\s+(Inc|Corp|Corporation|Ltd|LLC|Co|Holding|Holdings|Group|plc)\.?$",
                  "", name, flags=re.I).strip()

def anchor_name(name):
    if name in ANCHOR_OVERRIDES:
        return ANCHOR_OVERRIDES[name]
    words = []
    for w in re.findall(r"[\w\s*]+", short_name(name)):
        if w.lower() not in STOP:
            words.append(w.lower())
    return words[0] if words else short_name(name)

def build_query(name):
    anchor = anchor_name(name)
    clauses = " OR ".join(f'near20:"{anchor} {sig}"' for sig in SIGNALS)
    return f'({clauses}) sourcelang:english'

def gdelt_articles(company, start="20200101000000", end="20260710000000", retries = 4):
    anchor = anchor_name(company)
    params = {
        "query": build_query(company),
        "mode": "artlist",
        "format": "json",
        "startdatetime": start,
        "enddatetime": end,
        "maxrecords": 250,
        "sort": "dateasc",          # oldest first -> articles[0] is the earliest
    }
    for attempt in range(retries):
        try:
            r = requests.get(GDELT, params=params, headers=HEADERS, timeout=30)
            if r.status_code == 429:
                print("Throttled")
                time.sleep(5)
                wait = 10 * (attempt + 1)
                print(f" ~ {company}: 429, waiting {wait}s")
                time.sleep(wait)
                continue
            r.raise_for_status()
            if not r.text.strip():       # GDELT returns empty body on no results
                return []
            data = r.json()
            print("Articles obtained")
            return [
                {"company": company,
                 "anchor": anchor,
                 "seendate": a.get("seendate", ""),
                 "title":    a.get("title", ""),
                 "domain":   a.get("domain", ""),
                 "url":      a.get("url", ""),
                 "in_title": anchor.lower() in a.get("title", "").lower()}
                for a in data.get("articles", [])
            ]
        except requests.exceptions.Timeout:
            wait = 10 * (attempt + 1)
            print(f"  ~ {company}: timeout, waiting {wait}s")
            time.sleep(wait)
            continue
        except Exception as e:
            print(f"  ! {company}: {e}")
            return []
    return None


#print(build_query("Fanatics Holdings"))
companies_arr = companies("Set of IPO suspects.xlsx")
iterations = math.ceil(len(companies_arr)/BATCH_SIZE)

with open("throttled.txt", "a", encoding="utf-8") as tf, \
        open("no_articles.txt", "a", encoding="utf-8") as nf:
    for batch in range(2, iterations):
        all_news = []
        start = batch * BATCH_SIZE
        chunk = companies_arr[start: start + BATCH_SIZE]
        tf.write(f'Batch No. {batch} \n')
        nf.write(f"Batch No. {batch} \n")
        for i, company in enumerate(chunk, start=start):
            arts = gdelt_articles(company)

            if arts is None:
                tf.write(company + "\n")
                tf.flush()
                print(f"[{i+1}/{len(companies_arr)}] {company} -> THROTTLED, logged")
            elif len(arts) == 0:
                nf.write(company  + "\n")
                nf.flush()
                print(f"[{i+1}/{len(companies_arr)}] {company} -> 0 articles, logged")
            else:
                all_news.extend(arts)
                pd.DataFrame(all_news).to_csv(f"gdelt_batch_{batch}.csv", index=False)  # crash-safe
                print(f"[{i+1}/{len(companies_arr)}] {company} -> {len(arts)} articles")
            time.sleep(random.uniform(15,20))
        if batch < iterations - 1:
            time.sleep(random.uniform(300,500))

# news = pd.DataFrame(all_news)
# if news.empty:
#     print("No articles returned for anyone - check date / throttling")
# else:
#     news["date"] = pd.to_datetime(news["seendate"], format="%Y%m%dT%H%M%SZ", errors="coerce")
#     news = news.dropna(subset=["date"]).sort_values(["company", "date"])
#     first_coverage = (news.sort_values("date").groupby("company", as_index=False).first()[["company", "date", "title", "domain", "url"]])
#     first_coverage.to_excel("gdelt_first_coverage.xlsx", index=False)
#     news.to_excel("gdelt_article_log.xlsx", index=False)