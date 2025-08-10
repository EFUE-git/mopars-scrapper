import requests
from bs4 import BeautifulSoup
import json
import pandas as pd
import os
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

file_path = 'mopars scrape part number.xlsx'
df = pd.read_excel(file_path)
first_column = df.iloc[:, 0]
part_numbers = first_column.tolist()[0:3]

done = pd.read_excel("data.xlsx").iloc[:,0].tolist()
rem = [part for part in part_numbers if part not in done]

part_numbers = rem

cookies = {
    'GuidNew': '3b552d14-fd7f-4665-9851-91481ddba98e',
    '_gid': 'GA1.2.267298138.1721581332',
    'CartTotal': '0',
    '_ga_CX2P14KKNV': 'GS1.1.1721581331.1.1.1721583050.0.0.0',
    '_ga': 'GA1.1.212838830.1721581332',
    '_ga_D6LJY68X19': 'GS1.1.1721581331.1.1.1721583050.0.0.0',
}

headers = {
    'Accept': '*/*',
    'Accept-Language': 'en-GB,en-US;q=0.9,en;q=0.8',
    'Connection': 'keep-alive',
    'Content-Type': 'application/json',
    # 'Cookie': 'GuidNew=3b552d14-fd7f-4665-9851-91481ddba98e; _gid=GA1.2.267298138.1721581332; CartTotal=0; _ga_CX2P14KKNV=GS1.1.1721581331.1.1.1721583050.0.0.0; _ga=GA1.1.212838830.1721581332; _ga_D6LJY68X19=GS1.1.1721581331.1.1.1721583050.0.0.0',
    'If-Modified-Since': '0',
    'Referer': 'https://www.moparpartsgiant.com/parts/mopar-anti-lock-brake-system~68143491ab.html',
    'Sec-Fetch-Dest': 'empty',
    'Sec-Fetch-Mode': 'cors',
    'Sec-Fetch-Site': 'same-origin',
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36',
    'accessToken': '',
    'currentHost': 'www.moparpartsgiant.com',
    'currentUrl': 'https://www.moparpartsgiant.com/parts/mopar-anti-lock-brake-system~68143491ab.html',
    'guid': '3b552d14-fd7f-4665-9851-91481ddba98e',
    'logkey': '172158312493245.74215862788529',
    'sec-ch-ua': '"Not/A)Brand";v="8", "Chromium";v="126", "Google Chrome";v="126"',
    'sec-ch-ua-mobile': '?0',
    'sec-ch-ua-platform': '"Windows"',
    'site': 'MPG',
}

parent_url = "https://www.moparpartsgiant.com"

lock = threading.Lock()
all_rows = []

def fetch_part_data(part):
    row = {}
    row['Part Number'] = part
    params = {
        'searchText': f'{part}',
        'isConflict': 'false',
    }
    
    try:
        response = requests.get(
    'https://www.moparpartsgiant.com/api/search/search-words',
    params=params,
    cookies=cookies,
    headers=headers,
)

        print(part, response.status_code)
        url_json = json.loads(response.content)
        url = url_json['data']['redirectUrl']
        if url == "":
            print(url, part, "part not found")
            return
        url = parent_url + url
        row['Product Link'] = url
        print(url)
    except Exception as e:
        print(part, "redirect url not found", e)
        return

    try: 
        response = requests.get(url)
    except Exception as e:
        print(part, 'response error', e)
        return

    soup = BeautifulSoup(response.content, 'lxml')
    try:
        part_title = soup.find('h1', {'class': 'pn-detail-h1'}).get_text(strip=True, separator=' ')
        row['Part Title'] = part_title
    except Exception as e:
        print(part, 'Title not found , exception :', e)
    print(part_title)
    try:
        prod_desc_1 = soup.find('p', {'class': 'pn-detail-sub-desc'}).text.strip()
        row['Product Description_1'] = prod_desc_1
    except Exception as e:
        print(part, 'prod_desc_1 not found , exception :', e)

    try:
        info_table = soup.find('ul', {'class': 'pn-detail-list'})
        info_headers = [header.text.strip() for header in info_table.find_all('span')]
        info_values = [value.text.strip() for value in info_table.find_all('div')]
        for i, header in enumerate(info_headers):
            row[f'{header}'] = info_values[i]
    except Exception as e:
        print(part, "Error in info_table  : ", e)

    try:
        specs_headers = []
        specs_values = []
        for i, element in enumerate(soup.find('table', {'class': 'pn-spec-list'}).find_all('tr')):
            specs = element.find_all('td')
            if i == (len(soup.find('table', {'class': 'pn-spec-list'}).find_all('tr')) - 1):
                continue
            else:
                specs_headers.append(specs[0].text.strip())
                specs_values.append(specs[1].text.strip())
        for i, header in enumerate(specs_headers):
            row[f'{header}'] = specs_values[i]
    except Exception as e:
        print(part, "Error in specs_table : ", e)

    try:
        warn_tag = soup.find('div', {'class': 'pn-ca-warning part-number-ca'})
        warn_head = warn_tag.b.text.strip()
        warn_value = warn_tag.contents[1].text.strip()
        row[warn_head] = warn_value
    except Exception as e:
        print(part, "warning_tag : ", e)

    try:
        fitment_table = soup.find('table', {'class': 'fit-vehicle-list-table'})
        fitment_headers = [header.text.strip() for header in fitment_table.thead.find_all('th')]
        fitment_values = []
        for i, element in enumerate(fitment_table.tbody.find_all('tr')):
            for j, value in enumerate(element.find_all('td')):
                if i == 0:
                    fitment_values.append(value.text.strip())
                else:
                    fitment_values[j] += ' ; ' + value.text.strip()
        for i, header in enumerate(fitment_headers):
            row[f'{header}'] = fitment_values[i]
    except AttributeError:
        print(part, "No fitment_table found")
    except Exception as e:
        print(part, "fitment_table error : ", e)

    try:
        imgs_links = [img['src'] for img in soup.find('div', {'class': 'ab-carousel-list'}).find_all('img')]
        imgs_links = [parent_url + img for img in imgs_links]
        for i, img in enumerate(imgs_links):
            row[f'Image Url-{i+1}'] = imgs_links[i]
            row[f'Image Name-{i+1}'] = f"{part}-{i+1}"
    except AttributeError:
        print(part, "No images found")
    except Exception as e:
        print(part, "Imgs errors : ", e)

    with lock:
        all_rows.append(row)
        print(f"Appended row for part {part}: {row}")

def write_all_rows_to_excel():
    # Read existing data from the file
    existing_df = pd.read_excel('data.xlsx') if os.path.exists('data.xlsx') else pd.DataFrame()
    
    # Convert all rows list to DataFrame
    rows_df = pd.DataFrame(all_rows)
    
    # Append new rows to existing data
    updated_df = pd.concat([existing_df, rows_df], ignore_index=True)
    
    # Write the updated DataFrame back to the file
    updated_df.to_excel('data.xlsx', index=False)
    print("All rows written to Excel")

def run_threads(num_threads, part_numbers):
    # Split part numbers into sublists for each thread
    part_sublist = [part_numbers[i::num_threads] for i in range(num_threads)]
    
    with ThreadPoolExecutor(max_workers=num_threads) as executor:
        futures = []
        for sublist in part_sublist:
            futures.extend([executor.submit(fetch_part_data, part) for part in sublist])
        for future in as_completed(futures):
            future.result()  # This will raise an exception if one occurred in the thread

    write_all_rows_to_excel()

# Define the number of threads
num_threads = 15
run_threads(num_threads, part_numbers)
