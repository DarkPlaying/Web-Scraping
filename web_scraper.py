import requests
from bs4 import BeautifulSoup
import csv
import os

def scrape_website(url, output_file='scraped_data.csv'):
    print(f"Scraping {url}...")
    
    try:
        # 1. Fetch the page
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }
        response = requests.get(url, headers=headers, timeout=10)
        response.raise_for_status()
        
        # 2. Parse HTML
        soup = BeautifulSoup(response.text, 'html.parser')
        
        # 3. Extract data (example: page title and all H2 headers)
        title = soup.title.string if soup.title else "No Title"
        headers_h2 = [h2.get_text(strip=True) for h2 in soup.find_all('h2')]
        
        print(f"Page Title: {title}")
        print(f"Found {len(headers_h2)} H2 headers.")
        
        # 4. Save to CSV
        with open(output_file, 'w', encoding='utf-8', newline='') as f:
            writer = csv.writer(f)
            writer.writerow(['Type', 'Content'])
            writer.writerow(['Title', title])
            for h2 in headers_h2:
                writer.writerow(['H2 Header', h2])
                
        print(f"Success! Data saved to {output_file}")
        
    except Exception as e:
        print(f"Error during scraping: {str(e)}")

if __name__ == "__main__":
    # Test URL (using a simple static site for the demo)
    target_url = "https://example.com"
    scrape_website(target_url)
