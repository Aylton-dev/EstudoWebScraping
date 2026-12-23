from urllib.parse import urljoin
import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter 

# puxar os dados com o beautifulSoup
url = "https://books.toscrape.com/"
resp = requests.get(url, timeout=10)
resp.raise_for_status()
resp.encoding = "utf-8"
soup = BeautifulSoup(resp.text, 'html.parser')

categories = soup.select("div.side_categories ul li ul li a")
livros = []

for category in categories:
    name_category = category.get_text(strip=True)
    url_category = urljoin(url, category["href"])

    while url_category:
        req = requests.get(url_category, timeout=10)
        req.raise_for_status()
        req.encoding = "utf-8"
        soup_category = BeautifulSoup(req.text, 'html.parser')

        for article in soup_category.select("article.product_pod"):
            livros.append({
                "titulo": article.h3.a['title'],
                "preco": article.select_one('p.price_color').get_text(strip=True),
                "categoria": name_category,
                "url": urljoin(url_category, article.h3.a['href']), 
            })

        proximo = soup_category.select_one("li.next a")
        if proximo:
            url_category = urljoin(url_category,proximo['href'])
        else:
            url_category = None

print(f"Total de livros coletados: {len(livros)}")
print(livros[0])


# formatar os dados com o pandas
df = pd.DataFrame(livros)
df["preco_num"] = (
    df["preco"]
    .astype(str)
    .str.extract(r"(\d+(?:\.\d+)?)", expand=False)
    .astype(float)
)


df["_category_ordem"] = df["categoria"].fillna("").str.strip().str.lower()

df_ordenado = (
    df.sort_values(
        by=["_category_ordem", "preco_num", "titulo"],
        ascending=[True, False, True],
        kind="mergesort",
    )
    .drop(columns=["_category_ordem", "preco"])
    .reset_index(drop=True)
)

# transformar em excel
archive = "livrosOrdenados.xlsx"
with pd.ExcelWriter(archive, engine="openpyxl") as writer:
    df_ordenado.to_excel(writer, sheet_name="Livros", index=False)

wb = load_workbook(archive)
ws = wb["Livros"]

header_fill = PatternFill("solid", fgColor="1F4E78")
header_font = Font(color="FFFFFF", bold=True)

for cell in ws[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")

ws.freeze_panes = "A2"
ws.auto_filter.ref = ws.dimensions

col_preco = list(df_ordenado.columns).index("preco_num") + 1
ws.cell(row=1, column=col_preco, value="preco (£)")

for row in range(2, ws.max_row + 1):
    celula = ws.cell(row=row, column=col_preco)
    celula.number_format = "£#,##0.00"

for col_idx in range(1, ws.max_column + 1):
    letra = get_column_letter(col_idx)
    maior = max(
        len(str(ws.cell(row=r, column=col_idx).value or ""))
        for r in range(1, min(ws.max_row + 1, 200))
    )
    ws.column_dimensions[letra].width = min(max(maior + 4, 14), 55)

wb.save(archive)