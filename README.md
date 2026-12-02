# GED Listing Output Automation

```bash
pip install -r requirements.txt
streamlit run app.py
```

Keep `app.py` and `processors.py` in the same folder.

## Files
- `app.py` - Streamlit UI: region dropdown, marketplace buttons (Tiktok shown for MY only), Input / Ecom Tracker / Category / Image uploads (xlsx or csv), Run, status message, centred Download button.
- `processors.py` - all mapping rules for Lazada, Shopee, Zalora and Tiktok (plain Python, usable without Streamlit).

## Run rules
1. Region must be selected, then marketplace, then the Input file - each missing one stops the run with a message, in that order.
2. Ecom Tracker, Category and Image are optional; a missing one is treated as blank data and never raises an error.
3. Download appears only after a successful run. File names: `Lazada PH_Output.xlsx`, `Shopee SG_Output.xlsx`, `Zalora MY_Output.xlsx`, ..., `TiktokMY_Output.xlsx`.

## Marketplace notes
| Marketplace | Layout | Specs from the Category file |
|---|---|---|
| Lazada | parent + child rows, 68 columns | "Item Spec" sheet -> Product Specification 3-10 (1-2 are color_family / size), parent rows only |
| Shopee | parent + child rows, 53 columns | "Item Spec" sheet -> Product Specification 1-10, parent and child rows |
| Zalora | one row per EAN, 18 columns | "Browse Nodes" sheet -> browseNodes / SubcatType |
| Tiktok (MY only) | one row per EAN, 28 columns incl. Article No | Category from the Category file; Main Category from rules in the prompt |

## Decisions where the prompt is silent or inconsistent
- Tiktok Main Category: the prompt lists Gloves/Balls twice (Accessories, then Sports & Outdoor) - the later one is used. Apparel lists Male and Female only - Unisex follows Male, as the prompt does for Socks.
- Suits/Polos size-chart links in the Shopee prompt are cut off (no `.jpg`); the Men Tops link is used.
- The tool is titled "GED Listing Output Automation" (business rule in the prompt); the document heading says "PUMA Listing Automation".
