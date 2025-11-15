import pandas as pd
import requests
import re

OUTPUT_PATH = "sp500_constituents.xlsx"

def extract_df_from_tables(tables):
    """
    Cherche une table avec une colonne 'Symbol' et reconstruit
    un DataFrame propre avec Symbol, Company, Sector, SubIndustry, HQ, DateAdded si dispo.
    """
    for df in tables:
        cols = [str(c).strip() for c in df.columns]

        # repère une colonne de type "Symbol"
        sym_candidates = [
            c for c in df.columns
            if re.search(r"\bSymbol\b", str(c), flags=re.I)
        ]
        if not sym_candidates:
            continue

        sym_col = sym_candidates[0]
        df2 = df.copy()
        df2["Symbol"] = (
            df2[sym_col]
            .astype("string")
            .str.strip()
            .dropna()
        )

        # Company / Security / Name
        company_col = None
        for c in df.columns:
            c_low = str(c).lower()
            if "security" in c_low or "company" in c_low or "name" in c_low:
                company_col = c
                break
        df2["Company"] = (
            df2[company_col].astype("string").str.strip()
            if company_col is not None else df2["Symbol"]
        )

        # Sector
        sector_col = None
        for c in df.columns:
            c_low = str(c).lower()
            if "gics sector" in c_low or c_low == "sector" or "sector" in c_low:
                sector_col = c
                break
        df2["Sector"] = (
            df2[sector_col].astype("string").str.strip()
            if sector_col is not None else "Unknown"
        )

        # Sub-Industry
        sub_col = None
        for c in df.columns:
            c_low = str(c).lower()
            if "gics sub" in c_low or "sub-industry" in c_low:
                sub_col = c
                break
        df2["SubIndustry"] = (
            df2[sub_col].astype("string").str.strip()
            if sub_col is not None else ""
        )

        # HQ
        hq_col = None
        for c in df.columns:
            c_low = str(c).lower()
            if "headquarters" in c_low or "location" in c_low:
                hq_col = c
                break
        df2["HQ"] = (
            df2[hq_col].astype("string").str.strip()
            if hq_col is not None else ""
        )

        # DateAdded
        date_col = None
        for c in df.columns:
            c_low = str(c).lower()
            if "date first added" in c_low or "date added" in c_low:
                date_col = c
                break
        df2["DateAdded"] = (
            df2[date_col].astype("string").str.strip()
            if date_col is not None else ""
        )

        # Nettoyage final
        df2 = df2[df2["Symbol"] != ""]
        cols_keep = ["Symbol", "Company", "Sector", "SubIndustry", "HQ", "DateAdded"]
        return df2[cols_keep]

    return None


def build_sp500_excel(path: str = OUTPUT_PATH):
    wiki_urls = [
        "https://en.wikipedia.org/wiki/List_of_S%26P_500_companies?action=render",
        "https://en.wikipedia.org/wiki/List_of_S%26P_500_companies",
    ]
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "en-US,en;q=0.9",
        "Accept": "text/html,application/xhtml+xml",
        "Referer": "https://en.wikipedia.org/",
    }

    # 1) Wikipedia (2 variantes d'URL)
    for url in wiki_urls:
        try:
            print(f"Tentative Wikipedia: {url}")
            r = requests.get(url, headers=headers, timeout=25)
            r.raise_for_status()
            tables = pd.read_html(r.text, flavor="lxml")
            df_w = extract_df_from_tables(tables)
            if df_w is not None and not df_w.empty:
                # ⚠️ pour Polygon, on NE remplace PAS les points (BRK.B reste BRK.B)
                df_w["Symbol"] = df_w["Symbol"].astype("string").str.strip()
                df_w = df_w[df_w["Symbol"] != ""].copy()
                df_w.to_excel(path, index=False)
                print(f"OK: {len(df_w)} lignes écrites dans {path} (Wikipedia).")
                return
        except Exception as e:
            print(f"Échec Wikipedia ({url}) : {e}")

    # 2) Fallback Slickcharts
    try:
        print("Tentative Slickcharts…")
        sc_headers = headers | {"Referer": "https://www.slickcharts.com/sp500"}
        sc = requests.get("https://www.slickcharts.com/sp500", headers=sc_headers, timeout=20)
        sc.raise_for_status()
        tables = pd.read_html(sc.text)
        df_sc = None
        for df in tables:
            if "Symbol" in df.columns:
                df_sc = df.copy()
                break
        if df_sc is None:
            raise RuntimeError("Aucune table avec colonne 'Symbol' trouvée sur Slickcharts.")

        df_sc["Symbol"] = df_sc["Symbol"].astype("string").str.strip()
        df_sc = df_sc[df_sc["Symbol"] != ""].copy()
        # on essaie d'avoir un nom d'entreprise si dispo
        if "Company" not in df_sc.columns and "Company Name" in df_sc.columns:
            df_sc["Company"] = df_sc["Company Name"]
        elif "Company" not in df_sc.columns:
            df_sc["Company"] = df_sc["Symbol"]
        df_sc["Sector"] = "Unknown"
        df_sc["SubIndustry"] = ""
        df_sc["HQ"] = ""
        df_sc["DateAdded"] = ""
        cols_keep = ["Symbol", "Company", "Sector", "SubIndustry", "HQ", "DateAdded"]
        df_sc = df_sc[cols_keep]
        df_sc.to_excel(path, index=False)
        print(f"OK: {len(df_sc)} lignes écrites dans {path} (Slickcharts).")
        return
    except Exception as e:
        print(f"Échec Slickcharts : {e}")

    raise RuntimeError("Impossible de récupérer la liste S&P 500 depuis Wikipedia ou Slickcharts.")


if __name__ == "__main__":
    build_sp500_excel()
