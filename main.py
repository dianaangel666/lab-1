import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

def get_chitai_gorod_books():
    url = 'https://www.chitai-gorod.ru/search/python-en'
    
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
    }

    try:
        response = requests.get(url, headers=headers, timeout=10)
        response.raise_for_status()
    except Exception as e:
        print(f"Ошибка при загрузке страницы: {e}")
        return

    soup = BeautifulSoup(response.text, 'html.parser')

    wb = Workbook()
    ws = wb.active
    ws.title = "Книги по Python"
    ws.append(["Название", "Автор", "Цена"])

    books = soup.find_all('article', class_='product-card-base')
    print(f"Найдено книг: {len(books)}")

    if not books:
        return

    for book in books[:20]:
        title_tag = book.find('a', class_='product-card-base__title')
        title = title_tag.get_text(strip=True) if title_tag else 'Нет названия'

        author_tag = book.find('span', class_='product-card-base__subtitle')
        author = author_tag.get_text(strip=True) if author_tag else 'Автор не указан'

        price_div = book.find('div', class_='product-card-base__price')
        price = 'Нет цены'
        
        if price_div:
            current_price_tag = price_div.find('span', class_='price__current')
            if current_price_tag:
                price = current_price_tag.get_text(strip=True)
            else:
                price = price_div.get_text(strip=True).replace('\n', ' ').strip()

        ws.append([title, author, price])

    wb.save("books.xlsx")

if __name__ == '__main__':
    get_chitai_gorod_books()
