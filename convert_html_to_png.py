# Fast HTML to PNG converter using selenium
# This is MUCH faster than kaleido for plotly graphs

import os
import time
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

def setup_chrome_driver():
    """Setup headless Chrome browser"""
    chrome_options = Options()
    chrome_options.add_argument('--headless')  # Run in background
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--window-size=1400,900')
    
    try:
        driver = webdriver.Chrome(options=chrome_options)
        return driver
    except Exception as e:
        print(f"Error: {e}")
        print("\nPlease install ChromeDriver:")
        print("1. Download from: https://chromedriver.chromium.org/")
        print("2. Or run: pip install webdriver-manager")
        return None

def convert_html_to_png(html_file, output_png):
    """Convert single HTML file to PNG"""
    driver = setup_chrome_driver()
    if not driver:
        return False
    
    try:
        # Load HTML file
        file_url = f"file:///{html_file.replace(os.sep, '/')}"
        driver.get(file_url)
        
        # Wait for plotly to render
        time.sleep(2)
        
        # Take screenshot
        driver.save_screenshot(output_png)
        driver.quit()
        return True
    except Exception as e:
        print(f"Error converting {html_file}: {e}")
        driver.quit()
        return False

def main():
    print("="*70)
    print("HTML TO PNG CONVERTER")
    print("="*70)
    
    graphs_dir = r'C:\Users\ahmed\Pictures\research\paper_graphs'
    
    # Find all HTML files
    html_files = [f for f in os.listdir(graphs_dir) if f.endswith('.html')]
    
    if not html_files:
        print("No HTML files found!")
        return
    
    print(f"\nFound {len(html_files)} HTML files to convert...")
    print()
    
    start_time = time.time()
    converted = 0
    
    for html_file in html_files:
        html_path = os.path.join(graphs_dir, html_file)
        png_file = html_file.replace('.html', '.png')
        png_path = os.path.join(graphs_dir, png_file)
        
        print(f"Converting: {html_file}...", end=" ")
        
        if convert_html_to_png(html_path, png_path):
            print("[OK]")
            converted += 1
        else:
            print("[FAILED]")
    
    total_time = time.time() - start_time
    
    print()
    print("="*70)
    print(f"Converted {converted}/{len(html_files)} files in {total_time:.1f} seconds")
    print(f"Location: {graphs_dir}")
    print("="*70)

if __name__ == "__main__":
    main()
