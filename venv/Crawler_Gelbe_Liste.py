import json
import os
import re
import time

import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.options import Options

path = os.path.dirname(os.path.abspath(__file__))  # Ausgabe im Ordner des Skripts
output_file = os.path.join(path, 'Gelbe_Liste_Hersteller.xlsx')
cache_file = os.path.join(path, 'Gelbe_Liste_Hersteller_cache.json')  # ermöglicht Fortsetzen nach Abbruch
base_url = 'https://www.gelbe-liste.de'
delay = 0.5  # Sekunden zwischen den Seitenaufrufen

# Label auf der Detailseite -> Spaltenname
fields = {'Firma': 'Firma', 'Strasse': 'Straße', 'Ort': 'PLZ Ort', 'Telefon': 'Telefon', 'Telefax': 'Telefax',
          'E-Mail': 'E-Mail', 'Internet': 'Website'}

########################################################################################################################
# Browser

def start_driver():
    options = Options()
    options.add_argument('--headless=new')
    options.add_argument('--window-size=1280,1000')
    options.page_load_strategy = 'eager'
    # Headless-Chrome meldet sich sonst als "HeadlessChrome" und wird von der Seite abgewiesen
    options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                         '(KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36')
    options.add_argument('--disable-blink-features=AutomationControlled')
    options.add_experimental_option('prefs', {'profile.managed_default_content_settings.images': 2})
    return webdriver.Chrome(options=options)


def get_soup(driver, url, retries=3):
    for attempt in range(retries):
        try:
            driver.get(url)
            time.sleep(delay)
            return BeautifulSoup(driver.page_source, 'html.parser')
        except Exception as e:
            print(f'  Fehler bei {url} ({attempt + 1}/{retries}): {e}')
            time.sleep(3 * (attempt + 1))
    return None

########################################################################################################################
# Herstellerliste (Paginierung /hersteller?page=N)

def collect_manufacturer_links(driver):
    links = {}
    page = 1
    while True:
        soup = get_soup(driver, f'{base_url}/hersteller?page={page}')
        if soup is None:
            break
        found = {a['href']: a.get_text(strip=True) for a in soup.find_all('a', href=re.compile(r'^/hersteller/.+_\d+$'))}
        new = {h: n for h, n in found.items() if h not in links}
        if not new:
            break
        links.update(new)
        print(f'Liste Seite {page}: {len(new)} Hersteller (gesamt {len(links)})')
        page += 1
    return links

########################################################################################################################
# Detailseite

def parse_manufacturer(soup, href, name):
    row = {'Name': name, 'URL': base_url + href}
    h1 = soup.find('h1')
    if h1:
        row['Name'] = h1.get_text(strip=True)
    for label_div in soup.select('div.col-sm-4'):
        label = label_div.get_text(strip=True).rstrip(':')
        if label not in fields:
            continue
        value_div = label_div.find_next_sibling('div')
        if value_div is None:
            continue
        items = [li.get_text(strip=True) for li in value_div.find_all('li')]
        row[fields[label]] = '; '.join(items) if items else value_div.get_text(' ', strip=True)
    # Website ggf. aus dem href statt dem Linktext
    for li in soup.select('div.col-sm-4:-soup-contains("Internet") + div a[href]'):
        row['Website'] = li['href']
        break
    m = re.match(r'(\d{4,5})\s+(.*)', row.get('PLZ Ort', ''))
    row['PLZ'], row['Ort'] = (m.group(1), m.group(2)) if m else ('', row.get('PLZ Ort', ''))
    row.pop('PLZ Ort', None)
    return row

########################################################################################################################
# Hauptprogramm

def main():
    cache = {}
    if os.path.exists(cache_file):
        with open(cache_file, encoding='utf-8') as f:
            cache = json.load(f)
        print(f'{len(cache)} Hersteller aus Cache geladen')

    driver = start_driver()
    try:
        links = collect_manufacturer_links(driver)
        print(f'{len(links)} Hersteller gefunden')
        for i, (href, name) in enumerate(links.items(), 1):
            if href in cache:
                continue
            soup = get_soup(driver, base_url + href)
            if soup is None:
                continue
            cache[href] = parse_manufacturer(soup, href, name)
            print(f'[{i}/{len(links)}] {cache[href]["Name"]}')
            if i % 50 == 0:
                with open(cache_file, 'w', encoding='utf-8') as f:
                    json.dump(cache, f, ensure_ascii=False)
    finally:
        with open(cache_file, 'w', encoding='utf-8') as f:
            json.dump(cache, f, ensure_ascii=False)
        driver.quit()

    columns = ['Name', 'Firma', 'Straße', 'PLZ', 'Ort', 'Telefon', 'Telefax', 'E-Mail', 'Website', 'URL']
    df = pd.DataFrame(cache.values()).reindex(columns=columns)
    df.to_excel(output_file, index=False)
    print(f'{len(df)} Hersteller in {output_file} gespeichert')


if __name__ == '__main__':
    main()
