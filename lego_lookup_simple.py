#!/usr/bin/env python3
"""
LEGO Set Lookup System - Simple Version
========================================
A simplified version that can work without API keys using web scraping
as a fallback method to get LEGO set information.

Author: Assistant
Date: October 2025
"""

import csv
import json
import logging
import re
import time
from pathlib import Path
from typing import Dict, List, Optional
from dataclasses import dataclass, asdict

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from PIL import Image
from io import BytesIO

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

@dataclass
class LegoSet:
    """Data class to store LEGO set information"""
    set_number: str
    name: str = "Unknown"
    theme: str = "Unknown"
    year: int = 0
    piece_count: int = 0
    minifigs: int = 0
    retail_price: float = 0.0
    current_value: float = 0.0
    new_value: float = 0.0
    used_value: float = 0.0
    sell_price: float = 0.0
    image_url: str = ""
    source_url: str = ""
    availability: str = "Unknown"
    description: str = ""

class BricksetScraper:
    """Scraper for Brickset website"""
    
    BASE_URL = "https://brickset.com/sets"
    
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })
    
    def search_set(self, set_number: str) -> Optional[Dict]:
        """Search for a LEGO set on Brickset"""
        try:
            # Clean set number
            clean_number = re.sub(r'[^0-9-]', '', set_number)

            # Try with -1 suffix if not already present
            if '-' not in clean_number:
                search_url = f"{self.BASE_URL}/{clean_number}-1"
            else:
                search_url = f"{self.BASE_URL}/{clean_number}"

            response = self.session.get(search_url, timeout=10)
            if response.status_code != 200:
                return None

            soup = BeautifulSoup(response.content, 'html.parser')
            
            # Extract information from the page
            set_info = {}

            # Try to find set details - updated to match current Brickset HTML
            title_elem = soup.find('h1')
            if title_elem:
                set_info['name'] = title_elem.text.strip()

            # Find meta information - look for all dt/dd pairs
            dt_elements = soup.find_all('dt')

            for dt in dt_elements:
                dd = dt.find_next_sibling('dd')
                if not dd:
                    continue

                key = dt.text.strip().lower()
                value = dd.text.strip()

                if 'pieces' in key:
                    pieces_match = re.search(r'\d+', value.replace(',', ''))
                    if pieces_match:
                        set_info['pieces'] = int(pieces_match.group())
                elif 'year' in key and 'released' in key:
                    year_match = re.search(r'\d{4}', value)
                    if year_match:
                        set_info['year'] = int(year_match.group())
                elif key == 'theme':
                    set_info['theme'] = value
                elif 'rrp' in key or ('retail' in key and 'price' in key):
                    # Look for price like $149.99 or £129.99
                    price_match = re.search(r'[\d.]+', value.replace(',', ''))
                    if price_match:
                        set_info['retail_price'] = float(price_match.group())
                elif 'current value' in key:
                    # Extract New and Used prices
                    value_text = dd.get_text()
                    new_match = re.search(r'New:\s*~?\$?([\d,]+)', value_text)
                    used_match = re.search(r'Used:\s*~?\$?([\d,]+)', value_text)

                    if new_match:
                        set_info['new_value'] = float(new_match.group(1).replace(',', ''))
                    if used_match:
                        set_info['used_value'] = float(used_match.group(1).replace(',', ''))
            
            # Find image - look for the main set image
            img_elem = soup.find('img', {'itemprop': 'image'})
            if not img_elem:
                # Try finding set image by URL pattern
                for img in soup.find_all('img'):
                    src = img.get('src', '')
                    if 'images.brickset.com/sets' in src:
                        img_elem = img
                        break

            if img_elem and img_elem.get('src'):
                set_info['image_url'] = img_elem['src']
                if not set_info['image_url'].startswith('http'):
                    set_info['image_url'] = 'https:' + set_info['image_url']
            
            set_info['source_url'] = response.url
            
            return set_info if set_info else None
            
        except Exception as e:
            logger.error(f"Error scraping Brickset for set {set_number}: {e}")
            return None

class RebrickableAPI:
    """Rebrickable API client"""

    BASE_URL = "https://rebrickable.com/api/v3/lego/sets"

    def __init__(self, api_key: str):
        self.api_key = api_key
        self.headers = {'Authorization': f'key {api_key}'}

    def get_set_info(self, set_number: str) -> Optional[Dict]:
        """Get set information from Rebrickable API"""
        try:
            clean_number = re.sub(r'[^0-9-]', '', set_number)
            if '-' not in clean_number:
                clean_number = f"{clean_number}-1"

            url = f"{self.BASE_URL}/{clean_number}/"
            response = requests.get(url, headers=self.headers, timeout=10)

            if response.status_code != 200:
                return None

            data = response.json()
            set_info = {
                'name': data.get('name', ''),
                'theme': data.get('set_num', ''),  # Will get theme from theme_id separately
                'year': data.get('year', 0),
                'pieces': data.get('num_parts', 0),
                'image_url': data.get('set_img_url', ''),
                'source_url': f"https://rebrickable.com/sets/{clean_number}/"
            }

            # Get theme name
            theme_id = data.get('theme_id')
            if theme_id:
                theme_url = f"https://rebrickable.com/api/v3/lego/themes/{theme_id}/"
                theme_resp = requests.get(theme_url, headers=self.headers, timeout=10)
                if theme_resp.status_code == 200:
                    theme_data = theme_resp.json()
                    set_info['theme'] = theme_data.get('name', 'Unknown')

            return set_info

        except Exception as e:
            logger.error(f"Error getting set info from Rebrickable: {e}")
            return None

class BrickOwlAPI:
    """BrickOwl API client"""

    BASE_URL = "https://api.brickowl.com/v1"

    def __init__(self, api_key: str):
        self.api_key = api_key

    def get_set_info(self, set_number: str) -> Optional[Dict]:
        """Get set information and pricing from BrickOwl API"""
        try:
            clean_number = re.sub(r'[^0-9-]', '', set_number)
            if '-' not in clean_number:
                clean_number = f"{clean_number}-1"

            # First, get the BOID (BrickOwl ID)
            id_params = {
                'key': self.api_key,
                'type': 'Set',
                'id': clean_number
            }
            id_response = requests.get(f"{self.BASE_URL}/catalog/id_lookup", params=id_params, timeout=10)

            if id_response.status_code != 200:
                return None

            id_data = id_response.json()
            boid = id_data.get('boid')

            if not boid:
                return None

            # Get catalog info
            lookup_params = {
                'key': self.api_key,
                'boid': boid
            }
            lookup_response = requests.get(f"{self.BASE_URL}/catalog/lookup", params=lookup_params, timeout=10)

            if lookup_response.status_code != 200:
                return None

            catalog_data = lookup_response.json()

            set_info = {
                'name': catalog_data.get('name', ''),
                'year': catalog_data.get('year_released', 0),
                'pieces': catalog_data.get('num_pieces', 0),
                'image_url': catalog_data.get('image_url', ''),
                'source_url': f"https://www.brickowl.com/catalog/lego-set-{boid}"
            }

            # Get pricing info
            avail_params = {
                'key': self.api_key,
                'boid': boid
            }
            avail_response = requests.get(f"{self.BASE_URL}/catalog/availability", params=avail_params, timeout=10)

            if avail_response.status_code == 200:
                avail_data = avail_response.json()
                # BrickOwl returns listings with prices
                if isinstance(avail_data, list) and len(avail_data) > 0:
                    # Get average prices for new and used
                    new_prices = [item.get('price', 0) for item in avail_data if item.get('condition') == 'New']
                    used_prices = [item.get('price', 0) for item in avail_data if item.get('condition') == 'Used']

                    if new_prices:
                        set_info['new_value'] = sum(new_prices) / len(new_prices)
                    if used_prices:
                        set_info['used_value'] = sum(used_prices) / len(used_prices)

            return set_info

        except Exception as e:
            logger.error(f"Error getting set info from BrickOwl: {e}")
            return None

class EbayScraper:
    """Scraper for eBay marketplace"""

    BASE_URL = "https://www.ebay.com"

    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })

    def get_pricing(self, set_number: str) -> Optional[Dict]:
        """Get pricing from eBay sold listings"""
        try:
            clean_number = re.sub(r'[^0-9-]', '', set_number)
            if '-' in clean_number:
                clean_number = clean_number.split('-')[0]

            # Search for sold LEGO sets
            url = f"{self.BASE_URL}/sch/i.html?_nkw=lego+{clean_number}&LH_Sold=1&LH_Complete=1"
            response = self.session.get(url, timeout=10)

            if response.status_code != 200:
                return None

            # Extract all prices from page text
            text = response.text
            price_matches = re.findall(r'\$[\d,]+\.?\d*', text)

            if not price_matches:
                return None

            # Convert to floats
            prices = []
            for price_str in price_matches:
                try:
                    price = float(price_str.replace('$', '').replace(',', ''))
                    # Filter reasonable LEGO prices (between $1 and $1000)
                    if 1.0 < price < 1000.0:
                        prices.append(price)
                except:
                    continue

            if len(prices) < 3:  # Need at least a few data points
                return None

            # Remove outliers (top and bottom 20%)
            prices.sort()
            trim = int(len(prices) * 0.2)
            if trim > 0:
                prices = prices[trim:-trim]

            avg_price = sum(prices) / len(prices)

            return {
                'avg_sold_price': avg_price,
                'sample_size': len(prices)
            }

        except Exception as e:
            logger.warning(f"Error getting eBay prices for set {set_number}: {e}")
            return None

class BrickLinkScraper:
    """Scraper for BrickLink website (for price information)"""

    BASE_URL = "https://www.bricklink.com"

    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })

    def get_set_info(self, set_number: str) -> Optional[Dict]:
        """Get basic set information from BrickLink as fallback"""
        try:
            clean_number = re.sub(r'[^0-9-]', '', set_number)
            if '-' not in clean_number:
                clean_number = f"{clean_number}-1"

            url = f"{self.BASE_URL}/v2/catalog/catalogitem.page?S={clean_number}"
            response = self.session.get(url, timeout=10)
            if response.status_code != 200:
                return None

            soup = BeautifulSoup(response.content, 'html.parser')
            set_info = {}

            # Get set name from h1
            h1 = soup.find('h1')
            if h1:
                set_info['name'] = h1.text.strip()

            # Get theme
            theme_link = soup.find('a', href=lambda x: x and '/catalogList.asp?catType=S&catString=' in x)
            if theme_link:
                set_info['theme'] = theme_link.text.strip()

            # Extract year and pieces from page text
            text_content = soup.get_text()
            year_match = re.search(r'(19|20)\d{2}', text_content)
            if year_match:
                set_info['year'] = int(year_match.group())

            pieces_match = re.search(r'(\d+)\s*Pieces?', text_content, re.IGNORECASE)
            if pieces_match:
                set_info['pieces'] = int(pieces_match.group(1))

            set_info['source_url'] = response.url

            return set_info if set_info else None

        except Exception as e:
            logger.error(f"Error scraping BrickLink for set {set_number}: {e}")
            return None

    def get_price_info(self, set_number: str) -> Optional[Dict]:
        """Get price information from BrickLink price guide"""
        try:
            # Note: BrickLink has strong anti-scraping measures
            # This is a simplified example
            clean_number = re.sub(r'[^0-9-]', '', set_number)
            
            # Price guide URL
            url = f"{self.BASE_URL}/v2/catalog/catalogitem.page?S={clean_number}-1"
            
            response = self.session.get(url, timeout=10)
            if response.status_code != 200:
                return None
            
            soup = BeautifulSoup(response.content, 'html.parser')
            
            price_info = {}
            
            # Look for price guide section (simplified)
            # In reality, BrickLink loads prices dynamically via JavaScript
            price_section = soup.find('div', class_='pciPGContent')
            if price_section:
                # Extract average prices (this is a simplified example)
                price_tables = price_section.find_all('table')
                for table in price_tables:
                    if 'Used' in table.text:
                        # Extract used price
                        price_match = re.search(r'\$?([\d.]+)', table.text)
                        if price_match:
                            price_info['used_avg'] = float(price_match.group(1))
                    elif 'New' in table.text:
                        # Extract new price
                        price_match = re.search(r'\$?([\d.]+)', table.text)
                        if price_match:
                            price_info['new_avg'] = float(price_match.group(1))
            
            return price_info if price_info else None
            
        except Exception as e:
            logger.warning(f"Could not get BrickLink prices for set {set_number}: {e}")
            return None

class SimplifiedLegoLookup:
    """Simplified LEGO set lookup without requiring API keys"""

    def __init__(self, config_file: str = "config.json"):
        self.brickset_scraper = BricksetScraper()
        self.bricklink_scraper = BrickLinkScraper()
        self.ebay_scraper = EbayScraper()
        self.rebrickable_api = None
        self.brickowl_api = None

        # Try to load API keys
        try:
            config_path = Path(config_file)
            if config_path.exists():
                with open(config_path) as f:
                    config = json.load(f)

                    rebrickable_key = config.get('rebrickable', {}).get('api_key')
                    if rebrickable_key:
                        self.rebrickable_api = RebrickableAPI(rebrickable_key)
                        logger.info("Rebrickable API enabled")

                    brickowl_key = config.get('brickowl', {}).get('api_key')
                    if brickowl_key:
                        self.brickowl_api = BrickOwlAPI(brickowl_key)
                        logger.info("BrickOwl API enabled")
        except Exception as e:
            logger.warning(f"Could not load API config: {e}. Using web scraping only.")
    
    def lookup_set(self, set_number: str) -> LegoSet:
        """Lookup a LEGO set using web scraping"""
        lego_set = LegoSet(set_number=set_number)

        # Try Brickset first
        logger.info(f"Looking up set {set_number}...")
        brickset_info = self.brickset_scraper.search_set(set_number)

        if brickset_info:
            lego_set.name = brickset_info.get('name', lego_set.name)
            lego_set.theme = brickset_info.get('theme', lego_set.theme)
            lego_set.year = brickset_info.get('year', lego_set.year)
            lego_set.piece_count = brickset_info.get('pieces', lego_set.piece_count)
            lego_set.retail_price = brickset_info.get('retail_price', lego_set.retail_price)
            lego_set.new_value = brickset_info.get('new_value', lego_set.new_value)
            lego_set.used_value = brickset_info.get('used_value', lego_set.used_value)
            lego_set.image_url = brickset_info.get('image_url', lego_set.image_url)
            lego_set.source_url = brickset_info.get('source_url', lego_set.source_url)
        else:
            # Fallback to Rebrickable API if available
            if self.rebrickable_api:
                logger.info(f"  Brickset not found, trying Rebrickable API...")
                rebrickable_info = self.rebrickable_api.get_set_info(set_number)
                if rebrickable_info:
                    lego_set.name = rebrickable_info.get('name', lego_set.name)
                    lego_set.theme = rebrickable_info.get('theme', lego_set.theme)
                    lego_set.year = rebrickable_info.get('year', lego_set.year)
                    lego_set.piece_count = rebrickable_info.get('pieces', lego_set.piece_count)
                    lego_set.image_url = rebrickable_info.get('image_url', lego_set.image_url)
                    lego_set.source_url = rebrickable_info.get('source_url', lego_set.source_url)
                else:
                    # Final fallback to BrickLink scraping
                    logger.info(f"  Rebrickable not found, trying BrickLink...")
                    bricklink_info = self.bricklink_scraper.get_set_info(set_number)
                    if bricklink_info:
                        lego_set.name = bricklink_info.get('name', lego_set.name)
                        lego_set.theme = bricklink_info.get('theme', lego_set.theme)
                        lego_set.year = bricklink_info.get('year', lego_set.year)
                        lego_set.piece_count = bricklink_info.get('pieces', lego_set.piece_count)
                        lego_set.source_url = bricklink_info.get('source_url', lego_set.source_url)
            else:
                # No API, fallback to BrickLink scraping
                logger.info(f"  Brickset not found, trying BrickLink...")
                bricklink_info = self.bricklink_scraper.get_set_info(set_number)
                if bricklink_info:
                    lego_set.name = bricklink_info.get('name', lego_set.name)
                    lego_set.theme = bricklink_info.get('theme', lego_set.theme)
                    lego_set.year = bricklink_info.get('year', lego_set.year)
                    lego_set.piece_count = bricklink_info.get('pieces', lego_set.piece_count)
                    lego_set.source_url = bricklink_info.get('source_url', lego_set.source_url)

        # If we don't have pricing yet, try BrickOwl API
        if lego_set.new_value == 0 and lego_set.used_value == 0 and self.brickowl_api:
            logger.info(f"  No prices yet, trying BrickOwl API...")
            brickowl_info = self.brickowl_api.get_set_info(set_number)
            if brickowl_info:
                lego_set.new_value = brickowl_info.get('new_value', lego_set.new_value)
                lego_set.used_value = brickowl_info.get('used_value', lego_set.used_value)
                # Only update these if we don't have them yet
                if not lego_set.name or lego_set.name == "Unknown":
                    lego_set.name = brickowl_info.get('name', lego_set.name)
                if lego_set.year == 0:
                    lego_set.year = brickowl_info.get('year', lego_set.year)
                if lego_set.piece_count == 0:
                    lego_set.piece_count = brickowl_info.get('pieces', lego_set.piece_count)

        # If still no pricing, try eBay as final fallback
        if lego_set.new_value == 0 and lego_set.used_value == 0:
            logger.info(f"  Still no prices, trying eBay...")
            ebay_info = self.ebay_scraper.get_pricing(set_number)
            if ebay_info:
                avg_sold = ebay_info.get('avg_sold_price', 0)
                if avg_sold > 0:
                    # Estimate used price as 80% of average sold, new as 120%
                    lego_set.used_value = avg_sold * 0.8
                    lego_set.new_value = avg_sold * 1.2

        # Try to get price info from BrickLink (fallback)
        price_info = self.bricklink_scraper.get_price_info(set_number)
        if price_info:
            # Use average of used prices as current value
            lego_set.current_value = price_info.get('used_avg', lego_set.current_value)

        # Calculate sell price as 75% of the lower value between new and used
        if lego_set.new_value > 0 and lego_set.used_value > 0:
            lower_value = min(lego_set.new_value, lego_set.used_value)
            lego_set.sell_price = lower_value * 0.75
        elif lego_set.new_value > 0:
            lego_set.sell_price = lego_set.new_value * 0.75
        elif lego_set.used_value > 0:
            lego_set.sell_price = lego_set.used_value * 0.75

        return lego_set
    
    def create_spreadsheet(self, sets: List[LegoSet], output_file: str = "lego_sets.xlsx"):
        """Create an Excel spreadsheet with set information"""
        wb = Workbook()
        ws = wb.active
        ws.title = "LEGO Sets"
        
        # Define headers
        headers = [
            "Set Number",
            "Name",
            "Theme",
            "Year",
            "Pieces",
            "Retail Price",
            "New Value",
            "Used Value",
            "Sell Price",
            "Source URL"
        ]
        
        # Style for headers
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="0066CC", end_color="0066CC", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        # Add headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
        
        # Add data
        for row_idx, lego_set in enumerate(sets, 2):
            ws.cell(row=row_idx, column=1, value=lego_set.set_number)
            ws.cell(row=row_idx, column=2, value=lego_set.name)
            ws.cell(row=row_idx, column=3, value=lego_set.theme)
            ws.cell(row=row_idx, column=4, value=lego_set.year)
            ws.cell(row=row_idx, column=5, value=lego_set.piece_count)

            # Format prices
            retail_cell = ws.cell(row=row_idx, column=6, value=lego_set.retail_price)
            retail_cell.number_format = "$#,##0.00"

            new_value_cell = ws.cell(row=row_idx, column=7, value=lego_set.new_value)
            new_value_cell.number_format = "$#,##0.00"

            used_value_cell = ws.cell(row=row_idx, column=8, value=lego_set.used_value)
            used_value_cell.number_format = "$#,##0.00"

            sell_price_cell = ws.cell(row=row_idx, column=9, value=lego_set.sell_price)
            sell_price_cell.number_format = "$#,##0.00"

            # Add hyperlink to source
            if lego_set.source_url:
                ws.cell(row=row_idx, column=10).hyperlink = lego_set.source_url
                ws.cell(row=row_idx, column=10, value="View Source")
                ws.cell(row=row_idx, column=10).font = Font(color="0000FF", underline="single")
        
        # Adjust column widths
        column_widths = {
            'A': 12,  # Set Number
            'B': 40,  # Name
            'C': 20,  # Theme
            'D': 8,   # Year
            'E': 10,  # Pieces
            'F': 15,  # Retail Price
            'G': 15,  # New Value
            'H': 15,  # Used Value
            'I': 15,  # Sell Price
            'J': 15   # Source URL
        }
        
        for col, width in column_widths.items():
            ws.column_dimensions[col].width = width
        
        # Add borders
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for row in ws.iter_rows(min_row=1, max_row=len(sets)+1, min_col=1, max_col=10):
            for cell in row:
                cell.border = thin_border
        
        # Add summary row with totals
        summary_row = len(sets) + 2
        ws.cell(row=summary_row, column=1, value="TOTALS").font = Font(bold=True)

        # Total Retail
        total_retail = sum(s.retail_price for s in sets)
        retail_sum_cell = ws.cell(row=summary_row, column=6, value=total_retail)
        retail_sum_cell.number_format = "$#,##0.00"
        retail_sum_cell.font = Font(bold=True)

        # Total New Value
        total_new = sum(s.new_value for s in sets)
        new_sum_cell = ws.cell(row=summary_row, column=7, value=total_new)
        new_sum_cell.number_format = "$#,##0.00"
        new_sum_cell.font = Font(bold=True)

        # Total Used Value
        total_used = sum(s.used_value for s in sets)
        used_sum_cell = ws.cell(row=summary_row, column=8, value=total_used)
        used_sum_cell.number_format = "$#,##0.00"
        used_sum_cell.font = Font(bold=True)

        # Total Sell Price
        total_sell = sum(s.sell_price for s in sets)
        sell_sum_cell = ws.cell(row=summary_row, column=9, value=total_sell)
        sell_sum_cell.number_format = "$#,##0.00"
        sell_sum_cell.font = Font(bold=True)

        # Save the workbook
        wb.save(output_file)
        logger.info(f"Spreadsheet saved to {output_file}")
    
    def save_csv(self, sets: List[LegoSet], output_file: str):
        """Save set information to CSV file"""
        with open(output_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            
            # Write headers
            writer.writerow([
                "Set Number",
                "Name",
                "Theme",
                "Year",
                "Pieces",
                "Retail Price",
                "New Value",
                "Used Value",
                "Sell Price",
                "Source URL",
                "Image URL"
            ])

            # Write data
            for lego_set in sets:
                writer.writerow([
                    lego_set.set_number,
                    lego_set.name,
                    lego_set.theme,
                    lego_set.year,
                    lego_set.piece_count,
                    lego_set.retail_price,
                    lego_set.new_value,
                    lego_set.used_value,
                    lego_set.sell_price,
                    lego_set.source_url,
                    lego_set.image_url
                ])
        
        logger.info(f"CSV file saved to {output_file}")
    
    def process_file(self, input_file: str, output_file: str = "lego_sets.xlsx"):
        """Process a text file containing LEGO set numbers"""
        input_path = Path(input_file)
        
        if not input_path.exists():
            logger.error(f"Input file not found: {input_file}")
            return
        
        # Read set numbers from file
        set_numbers = []
        with open(input_path, 'r') as f:
            for line in f:
                # Clean the line and extract set number
                line = line.strip()
                if line and not line.startswith('#'):  # Skip comments
                    # Handle various formats
                    match = re.search(r'\d{4,5}(?:-\d)?', line)
                    if match:
                        set_numbers.append(match.group())
        
        if not set_numbers:
            logger.error("No valid set numbers found in input file")
            return
        
        logger.info(f"Found {len(set_numbers)} set numbers to process")
        
        # Look up each set
        sets = []
        for i, set_number in enumerate(set_numbers, 1):
            logger.info(f"Processing set {i}/{len(set_numbers)}: {set_number}")
            lego_set = self.lookup_set(set_number)
            sets.append(lego_set)

            # Rate limiting to be respectful to websites
            if i < len(set_numbers):
                time.sleep(1)  # Wait 1 second between requests

        # Sort sets by Theme (alphabetically), then by set number
        # Keep "Unknown" theme at the bottom
        def sort_key(lego_set):
            if lego_set.theme == "Unknown":
                return (1, lego_set.set_number)  # Unknown goes last
            else:
                return (0, lego_set.theme, lego_set.set_number)  # Known themes alphabetically

        sets.sort(key=sort_key)

        # Create spreadsheet
        self.create_spreadsheet(sets, output_file)
        
        # Also save as CSV
        csv_file = output_file.replace('.xlsx', '.csv')
        self.save_csv(sets, csv_file)
        
        logger.info(f"Processing complete! Files saved:")
        logger.info(f"  - Excel: {output_file}")
        logger.info(f"  - CSV: {csv_file}")
        
        # Print summary
        print("\n" + "="*50)
        print("SUMMARY")
        print("="*50)
        print(f"Total sets processed: {len(sets)}")
        
        identified = sum(1 for s in sets if s.name != "Unknown")
        print(f"Sets identified: {identified}/{len(sets)}")
        
        with_prices = sum(1 for s in sets if s.retail_price > 0)
        print(f"Sets with retail prices: {with_prices}")
        
        with_values = sum(1 for s in sets if s.current_value > 0)
        print(f"Sets with current values: {with_values}")
        
        print("="*50)


def main():
    """Main entry point"""
    import argparse
    
    parser = argparse.ArgumentParser(
        description="Look up LEGO set information and create a spreadsheet (Simple Version)"
    )
    parser.add_argument(
        "input_file",
        help="Text file containing LEGO set numbers (one per line)"
    )
    parser.add_argument(
        "-o", "--output",
        default="lego_sets.xlsx",
        help="Output Excel file name (default: lego_sets.xlsx)"
    )
    
    args = parser.parse_args()
    
    # Create lookup instance and process file
    lookup = SimplifiedLegoLookup()
    lookup.process_file(args.input_file, args.output)


if __name__ == "__main__":
    main()
