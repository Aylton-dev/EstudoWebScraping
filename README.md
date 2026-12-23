# Estudo de Web Scraping

Este projeto tem como objetivo estudar a coleta e o tratamento de dados da internet usando Python.

O script acessa o site de exemplo [Books to Scrape](https://books.toscrape.com/) e percorre as categorias disponíveis. Para cada livro, são coletados:

- Título
- Preço
- Categoria
- URL

Após a coleta, os dados são organizados com pandas:

1. Os preços são convertidos de texto para números.
2. Os livros são classificados por categoria, preço e título.
3. Os dados são exportados para o arquivo `livrosOrdenados.xlsx`.
4. O Excel é formatado com cabeçalho destacado, filtro, valores monetários e larguras de coluna ajustadas.

## Tecnologias utilizadas

- **requests**: faz as requisições HTTP ao site.
- **BeautifulSoup**: extrai os dados das páginas HTML.
- **pandas**: transforma, organiza e ordena os dados.
- **openpyxl**: cria e formata o arquivo Excel.

## Instalação

Na pasta do projeto, execute:

```bash
pip install -r requirements.txt
```

## Execução

Na pasta raiz do projeto, execute o script que contém o web scraping:

```bash
py src/Scrapper/ScraperWithExcel.py
```

Ao final da execução, o arquivo `livrosOrdenados.xlsx` será criado na pasta raiz do projeto.