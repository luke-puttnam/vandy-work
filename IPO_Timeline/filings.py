import requests, pandas as pd, time

HEADERS = {"User-Agent": "Luput Research lputtnam@gmail.com"}

def search_edgar(name, forms="S-1,DRS,424B4,RW", start="2000-01-01", end="2026-07-10"):
    url = "https://efts.sec.gov/LATEST/search-index"
    rows, frm = [], 0
    while True:
        params = {"q": f'"{name}"', "forms": forms,
                  "startdt": start, "enddt": end, "from": frm}
        try:
            r = requests.get(url, params=params, headers=HEADERS, timeout=30)
            r.raise_for_status()
            data = r.json()
            hits = data["hits"]["hits"]
        except Exception as e:            # network OR bad-response OR parse error
            print(f"  ! {name}: {e}")
            break
        if not hits:
            break
        for h in hits:
            src = h["_source"]
            filer = src["display_names"][0] if src.get("display_names") else ""
            if name.lower() not in filer.lower():
                continue
            forms_list = src.get("root_forms") or [""]   # guard empty root_forms
            rows.append({
                "company":   name,
                "filer":     filer,
                "form":      forms_list[0],
                "date":      src.get("file_date", ""),
                "accession": h["_id"].split(":")[0],
            })
        frm += len(hits)
        if frm >= data["hits"]["total"]["value"]:
            break
        time.sleep(0.15)
    return rows

def companies(file_path):
    df = pd.read_excel(file_path)
    return df["Company Name"].dropna().astype(str).str.strip().to_numpy()  # skip blanks


if __name__ == "__main__":
    companies_arr = companies("Set of IPO suspects.xlsx")

    all_rows = []
    for i, company in enumerate(companies_arr):
        all_rows.extend(search_edgar(company))
        pd.DataFrame(all_rows).to_csv("edgar_raw_checkpoint.csv", index=False)  # crash-safe
        print(f"[{i+1}/{len(companies_arr)}] {company} -> {len(all_rows)} rows so far")
        time.sleep(0.15)

    if all_rows:
        df = (pd.DataFrame(all_rows)
              .drop_duplicates("accession")
              .sort_values(["company", "date"])
              .reset_index(drop=True))
        df["date"] = pd.to_datetime(df["date"])
        df.to_excel("edgar_filings.xlsx", index=False)

        milestones = (df
                      .sort_values("date")
                      .groupby(["company", "form"], as_index=False)
                      .first()
                      .sort_values(["company", "date"])
                      .reset_index(drop=True))
        milestones.to_excel("edgar_milestones.xlsx", index=False)
        print(f"Saved {len(df)} filings, {len(milestones)} milestone rows.")