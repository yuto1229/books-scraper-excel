import logging
import time
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup as bs
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_URL = 'https://books.toscrape.com/'
MAX_PAGES = 3
REQUEST_TIMEOUT = 10
SLEEP_SECONDS = 1
OUTPUT_EXCEL = 'book.xlsx'
LOG_FILE = 'scraper.log'

HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/120.0.0.0 Safari/537.36'
    )
}

#記録係の作成
def setup_logger():

  logger = logging.getLogger('book_scraper')
  logger.setLevel(logging.INFO)

  if not logger.handlers:
    formatter = logging.Formatter(
     '%(asctime)s [%(levelname)s] %(message)s',
     datefmt='%Y-%m-%d %H:%M:%S',
     )

    file_handler = logging.FileHandler(LOG_FILE, encoding='utf-8')
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)
    logger.addHandler(stream_handler)

  return logger

#Webページからデータを集める
def fetch_books(base_url: str, max_pages: int, logger: logging.Logger):

  results = []
  current_url = base_url
  page = 1

  with requests.Session() as session:

    session.headers.update(HEADERS)

    while current_url and page <= max_pages:

      logger.info('%dページ目を取得中: %s', page, current_url)

      try:

        res = session.get(current_url, timeout=REQUEST_TIMEOUT)
        logger.info('HTTPステータスコード: %d', res.status_code)
        res.raise_for_status()

      except requests.exceptions.HTTPError as e:

        logger.error('HTTPエラーが発生しました: %s (%s)', e, current_url)
        break

      except requests.exceptions.Timeout:

        logger.error('タイムアウトが発生しました (%s秒): %s', REQUEST_TIMEOUT, current_url)
        break

      except requests.exceptions.RequestException as e:

        logger.error('通信エラーが発生しました: %s (%s)', e, current_url)
        break

      res.encoding = res.apparent_encoding
      soup = bs(res.text, 'html.parser')
      books = soup.select('article.product_pod')

      if not books:

        logger.warning('書籍要素が見つかりませんでした: %s', current_url)
        break

      for idx, book in enumerate(books, start=1):

        try:

          title = book.select_one('h3 > a')['title']
          price = book.select_one('p.price_color').get_text(strip=True)
          rating = book.select_one('p.star-rating')['class'][1]
          stock_el = book.select_one('p.instock.availability')
          stock = stock_el.get_text(strip=True) if stock_el is not None else '不明'

          results.append({
          'title' : title,
          'price' : price,
          'rating' : rating,
          'stock' : stock,
          })

        except (AttributeError, KeyError, IndexError, TypeError) as e:

          logger.warning(
           '%dページ目 %d件目の解析に失敗したためスキップします: %s',
            page, idx, e)
          continue

      next_link = soup.select_one('li.next a')
      if next_link and next_link.get('href'):
        current_url = urljoin(current_url, next_link['href'])
        page += 1
        time.sleep(SLEEP_SECONDS)
      else:
        current_url = None

  return results

#データ整形
def clean_data(results, logger):

  df = pd.DataFrame(results)

  df['price_gbp'] = (df['price'].str.replace('£', '', regex=False).str.strip().astype(float))

  rating_map = {'One':1, 'Two':2, 'Three':3, 'Four':4, 'Five':5}
  df['rating_num'] = df['rating'].map(rating_map)

  if df['rating_num'].isna().any():
    logger.warning('評価値のマッピングに失敗した行が%d件あります。', df['rating_num'].isna().sum())

  return df[['title', 'price_gbp', 'rating_num', 'stock']]

#デザイン
def save_to_excel(df, output_path, logger):

  sheet_name = 'Books'

  try:

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

      df.to_excel(writer, index=False, sheet_name=sheet_name)
      ws = writer.sheets[sheet_name]

      header_font = Font(name='Meiryo UI', size=10, bold=True, color='FFFFFF')
      header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
      body_font = Font(name='Meiryo UI', size=10)
      thin_side = Side(style='thin', color='BFBFBF')
      cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

      header_align = Alignment(horizontal='center', vertical='center')
      left_align = Alignment(horizontal='left', vertical='center')
      right_align = Alignment(horizontal='right', vertical='center')
      center_align = Alignment(horizontal='center', vertical='center')

      ws.row_dimensions[1].height = 26
      for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = cell_border

      for row_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 20
        for col_idx in range(1, ws.max_column + 1):
          cell = ws.cell(row=row_idx, column=col_idx)
          cell.font = body_font
          cell.border = cell_border

          col_name = ws.cell(row=1, column=col_idx).value
          if col_name == 'price_gbp':
            cell.alignment = right_align
            cell.number_format = '#,##0.00'
          elif col_name in ('rating_num', 'stock'):
            cell.alignment = center_align
          else:
            cell.alignment = left_align

      for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
          val = ws.cell(row=row_idx, column=col_idx).value
          if val is not None:
            val_len = len(str(val))
            if val_len > max_len:
              max_len = val_len
        ws.column_dimensions[col_letter].width = min(max_len + 4, 60)

      ws.auto_filter.ref = ws.dimensions
      ws.freeze_panes = 'A2'

    logger.info('Excelファイルを保存しました。: %s', output_path)
  except PermissionError:
    logger.error('ファイルを保存できません。%sを閉じてから再実行してください。', output_path)
  except Exception as e:
    logger.error('Excel保存中に予期しないエラーが発生しました。%s', e)

def main():

  logger = setup_logger()
  logger.info('スクレイピング処理を開始します。')

  results = fetch_books(BASE_URL, MAX_PAGES, logger)
  logger.info('合計取得件数: %d', len(results))

  if not results:
    logger.warning('取得できたデータがないため、Excel出力を中止します。')
    return

  df = clean_data(results, logger)
  save_to_excel(df, OUTPUT_EXCEL, logger)
  logger.info('全ての処理が完了しました。')

if __name__ == '__main__':
  main()

