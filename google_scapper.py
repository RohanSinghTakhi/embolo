import os
import requests
import time
import pandas as pd
from duckduckgo_search import DDGS
from PIL import Image
import io
import re
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage

# Folder to save images
SAVE_DIR = "medicine_images"
os.makedirs(SAVE_DIR, exist_ok=True)

# Input/Output Excel files
INPUT_FILE = "input.csv"   # Must have a column 'product'
OUTPUT_FILE = "output.xlsx"

API_KEY = "AIzaSyCxDBrB-_sCG_hsz4nWOCdJWqIPTiXK4kE"  # <-- Replace with your API key
CX = "711d2d4de30b1441b"     # <-- Replace with your Search Engine ID

def clean_medicine_name(med_name):
    """Clean medicine names for better search results"""
    cleaned = re.sub(r'\(.*?\)', '', med_name)
    cleaned = re.sub(r'\b(tablet|capsule|pack|of|\d+)\b', '', cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r'\s+', ' ', cleaned).strip()
    return cleaned

def has_white_background_fast(image_data):
    """Quick check for white background"""
    try:
        image = Image.open(io.BytesIO(image_data))
        thumbnail = image.resize((100, 100))
        pixels = list(thumbnail.getdata())
        
        white_count = sum(1 for pixel in pixels if all(c > 200 for c in pixel[:3]))
        white_ratio = white_count / len(pixels)
        return white_ratio > 0.6
    except:
        return False

def download_image_fast(url, timeout=3):
    """Fast image download with timeout"""
    try:
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
        response = requests.get(url, timeout=timeout, headers=headers)
        if response.status_code == 200:
            return response.content
    except:
        pass
    return None

def save_image(medicine_name, image_data):
    """Helper to save image"""
    filename = os.path.join(
        SAVE_DIR, 
        f"{medicine_name.lower().replace(' ', '_').replace('(', '').replace(')', '')}.jpg"
    )
    with open(filename, "wb") as f:
        f.write(image_data)
    return filename

def search_and_download_medicine_image(medicine_name, max_time=5):
    """Search and download medicine images only from Tata 1mg using Google Custom Search API"""
    start_time = time.time()
    cleaned_med = clean_medicine_name(medicine_name)

    queries = [
        f'{cleaned_med} site:1mg.com'
    ]

    for query in queries:
        try:
            url = "https://www.googleapis.com/customsearch/v1"
            params = {
                "q": query,
                "cx": CX,
                "key": API_KEY,
                "searchType": "image",
                "num": 10
            }
            response = requests.get(url, params=params, timeout=10)
            data = response.json()
            items = data.get("items", [])
            for item in items:
                if time.time() - start_time > max_time:
                    return None
                img_url = item["link"]
                image_data = download_image_fast(img_url, timeout=5)
                if not image_data:
                    continue
                # First, try white-background filter
                if has_white_background_fast(image_data):
                    return save_image(medicine_name, image_data)
                # Accept first valid image if no white background found
                return save_image(medicine_name, image_data)
        except Exception as e:
            print(f"Error searching for {medicine_name}: {e}")
    return None

def main():
    # Load medicines from input file
    if INPUT_FILE.lower().endswith('.csv'):
        df = pd.read_csv(INPUT_FILE)
    else:
        df = pd.read_excel(INPUT_FILE)
    
    if 'product' not in df.columns:
        print("❌ ERROR: Input Excel must have a column named 'product'")
        return
    
    image_paths = []
    
    for med in df['product']:
        print(f"Searching for: {med}")
        start_time = time.time()
        
        result = search_and_download_medicine_image(med, max_time=3)
        time.sleep(5)  # Add a 5-second delay between requests
        
        if result:
            print(f"✓ Downloaded: {result} (in {time.time()-start_time:.1f}s)")
            image_paths.append(result)
        else:
            print(f"✗ No suitable image found for {med} (in {time.time()-start_time:.1f}s)")
            image_paths.append("")
    
    # Add image paths to new column
    df['image'] = image_paths
    df['thumbnail'] = ""  # Placeholder for thumbnails
    
    # Save Excel (with paths + placeholder for thumbnails)
    df.to_excel(OUTPUT_FILE, index=False)
    
    # Load workbook again with openpyxl to insert thumbnails
    wb = load_workbook(OUTPUT_FILE)
    ws = wb.active
    
    for row_idx, img_path in enumerate(image_paths, start=2):  # Start=2 to skip header
        if img_path and os.path.exists(img_path):
            try:
                # Resize thumbnail to 120x120 for Excel
                thumb = Image.open(img_path)
                thumb.thumbnail((120, 120))
                if thumb.mode == "P":
                    thumb = thumb.convert("RGB")  # Convert palette images to RGB
                thumb_path = img_path.replace(".jpg", "_thumb.jpg")
                thumb.save(thumb_path)

                img_for_excel = XLImage(thumb_path)
                ws.add_image(img_for_excel, f"C{row_idx}")  # Column C = thumbnail
                ws.row_dimensions[row_idx].height = 100  # Adjust row height for larger thumbnail
            except Exception as e:
                print(f"❌ Error inserting thumbnail for {img_path}: {e}")
    
    # Adjust column widths
    ws.column_dimensions['A'].width = 40  # product
    ws.column_dimensions['B'].width = 60  # image path
    ws.column_dimensions['C'].width = 15  # thumbnail
    
    wb.save(OUTPUT_FILE)
    print(f"\n✅ Results with thumbnails saved to {OUTPUT_FILE}")

if __name__ == "__main__":
    main()
