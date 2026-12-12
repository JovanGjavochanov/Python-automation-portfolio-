# CSV & Excel Cleaner

A Python script that cleans messy spreadsheets and merges them into one tidy file.
Built as a portfolio sample for data-cleaning and automation work.

## What it fixes

| Problem in the raw files | After cleaning |
| --- | --- |
| Different headers: `Email`, `e-mail`, `Customer Name`, `customer` | One standard set of columns |
| Extra spaces and mixed case: `  Ana Petrovska `, `ANA.P@EXAMPLE.COM` | `Ana Petrovska`, `ana.p@example.com` |
| Mixed date formats: `2026-03-01`, `03/02/2026`, `5.3.2026` | `2026-03-01`, `2026-03-02`, `2026-03-05` |
| Mixed number formats: `"1,250.00"`, `1.020,00`, `€310.50` | `1250.00`, `1020.00`, `310.50` |
| Country spellings: `north macedonia`, `N. Macedonia` | `North Macedonia` |
| Empty rows and duplicate orders | Removed |
| Broken emails like `ivan@example` | Kept, but flagged in `email_valid` |
| Comma- and semicolon-separated files | Both read automatically |

## Before and after

Raw input (`sample_data/shop_a_orders.csv`, `sample_data/shop_b_orders.csv`):

```
Order ID, Customer Name ,Email,Order Date,Amount (EUR),Country
1001,  Ana Petrovska ,ANA.P@EXAMPLE.COM,2026-03-01,"1,250.00",North Macedonia
1002,Marko Ilievski,marko@example.com,03/02/2026,89.9,  north macedonia
...
order_id;customer;e-mail;date;amount;country
2002;  Petar Trajkov;PETAR@example.com ;2026-03-06;1.020,00;Greece
```

Cleaned output (`sample_data/cleaned_output.xlsx`):

```
order_id,customer,email,order_date,amount,country,email_valid,source_file
1001,Ana Petrovska,ana.p@example.com,2026-03-01,1250.0,North Macedonia,True,shop_a_orders.csv
1002,Marko Ilievski,marko@example.com,2026-03-02,89.9,North Macedonia,True,shop_a_orders.csv
2002,Petar Trajkov,petar@example.com,2026-03-06,1020.0,Greece,True,shop_b_orders.csv
...
```

Console summary:

```
Read 9 rows from 2 file(s)
Removed 1 empty rows and 1 duplicates
Flagged 1 invalid email(s)
Saved 7 clean rows to sample_data/cleaned_output.xlsx
```

## How to run

```bash
pip install -r requirements.txt
python csv_cleaner.py sample_data/*.csv -o cleaned.xlsx
```

Options:

- `-o cleaned.csv` saves CSV instead of Excel
- `--dayfirst` reads `03/02/2026` as 3 February instead of 2 March

The Excel output has auto-sized columns and a frozen header row.
The column rules live in `COLUMN_ALIASES` and `COUNTRY_FIXES` at the top of the script, so adapting it to a new client's files takes minutes.
