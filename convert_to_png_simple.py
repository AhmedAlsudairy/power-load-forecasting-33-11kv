# SIMPLEST METHOD: Convert HTML to PNG using html2image
# Install: pip install html2image

import os
import time

print("="*70)
print("INSTALLING html2image library...")
print("="*70)

import subprocess
import sys

# Install html2image
subprocess.check_call([sys.executable, "-m", "pip", "install", "html2image", "-q"])

print("\n[OK] Library installed!")
print("\n" + "="*70)
print("CONVERTING HTML TO PNG...")
print("="*70)

from html2image import Html2Image

# Setup converter
hti = Html2Image(output_path=r'C:\Users\ahmed\Pictures\research\paper_graphs')

graphs_dir = r'C:\Users\ahmed\Pictures\research\paper_graphs'

# Find all HTML files
html_files = [f for f in os.listdir(graphs_dir) if f.endswith('.html')]

print(f"\nFound {len(html_files)} HTML files")
print()

start_time = time.time()
converted = 0

for html_file in html_files:
    html_path = os.path.join(graphs_dir, html_file)
    png_file = html_file.replace('.html', '.png')
    
    print(f"Converting: {html_file}...", end=" ")
    
    try:
        # Convert with high quality settings
        hti.screenshot(
            html_file=html_path,
            save_as=png_file,
            size=(1200, 800)
        )
        print("[OK]")
        converted += 1
    except Exception as e:
        print(f"[FAILED] {str(e)[:30]}")

total_time = time.time() - start_time

print()
print("="*70)
print(f"CONVERSION COMPLETE!")
print("="*70)
print(f"Converted: {converted}/{len(html_files)} files")
print(f"Time: {total_time:.1f} seconds")
print(f"Location: {graphs_dir}")
print("="*70)
