# LEGO Set Lookup System

[![Python](https://img.shields.io/badge/python-3.7+-blue.svg)](https://www.python.org/downloads/)
[![License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

A comprehensive Python-based system that automatically looks up LEGO set information from multiple sources and generates detailed spreadsheets with pricing data, images, and market values.

## 🌟 Features

- **Multi-Source Data Integration**: Automatically pulls from 5 different sources:
  - Brickset (web scraping + API)
  - Rebrickable API
  - BrickOwl API
  - eBay sold listings
  - BrickLink (web scraping)

- **Comprehensive Set Information**:
  - Set name, theme, and year
  - Piece count and minifigure count
  - Retail prices (where available)
  - Current market values (New & Used)
  - Automatic sell price calculation (75% of lower value)
  - High-quality product images

- **Smart Fallback System**: If one source doesn't have data, automatically tries the next
- **Theme-Based Sorting**: Results organized alphabetically by LEGO theme
- **Professional Output**: Excel spreadsheets with formatting, images, and totals
- **No API Keys Required**: Works out-of-the-box with web scraping (APIs optional for better data)

## 📸 Screenshot

The system generates professional Excel spreadsheets with:
- Embedded product images
- New & Used market values
- Automatic sell price calculations
- Organized by theme
- Summary totals

## 🚀 Quick Start

### Installation

1. Clone this repository:
```bash
git clone https://github.com/YOUR_USERNAME/lego-lookup-system.git
cd lego-lookup-system
```

2. Create a virtual environment (recommended):
```bash
python3 -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

3. Install dependencies:
```bash
pip install -r requirements.txt
```

### Basic Usage (No API Keys Needed)

1. Create a text file with your LEGO set numbers (one per line):
```
42096
60104
70500
31033
```

2. Run the script:
```bash
python lego_lookup_simple.py your_sets.txt
```

3. Open the generated `lego_sets.xlsx` file!

## 🔑 Using with API Keys (Recommended)

For complete data including better pricing, get free API keys:

### 1. Get API Keys

- **Brickset**: https://brickset.com/tools/webservices/requestkey (instant, free)
- **Rebrickable**: https://rebrickable.com/api/ (instant, free)
- **BrickOwl**: https://www.brickowl.com → Profile → API Keys (requires free account)

### 2. Configure

Copy the example config and add your keys:
```bash
cp config.json.example config.json
```

Edit `config.json` with your API keys:
```json
{
  "brickset": {
    "api_key": "your_brickset_key"
  },
  "rebrickable": {
    "api_key": "your_rebrickable_key"
  },
  "brickowl": {
    "api_key": "your_brickowl_key"
  }
}
```

### 3. Run

```bash
python lego_lookup_simple.py your_sets.txt
```

The script will automatically use the APIs when available!

## 📋 Input File Format

The script accepts various formats:

```text
# Simple numbers
10280
75192

# With variant suffix
42131-1

# With text (will extract the number)
Set 10698
LEGO 60104

# Comments
# Star Wars sets
75192
75059
```

## 📊 Output

### Excel Spreadsheet (.xlsx)
- Professional formatting with color-coded headers
- Embedded product images
- Columns:
  - Set Number, Name, Theme, Year, Pieces
  - Retail Price
  - New Value, Used Value
  - **Sell Price** (automatically calculated as 75% of lower value)
  - Clickable source URLs
- **Summary row with totals** at bottom
- **Sorted by theme** alphabetically

### CSV File (.csv)
- Plain text backup of all data
- Import into any spreadsheet software

## 🔍 Data Sources Priority

The system tries sources in this order:

1. **Brickset** (scraping) - Best for retail prices and current market values
2. **Rebrickable API** - Best for set details, themes, piece counts
3. **BrickOwl API** - Additional pricing when available
4. **eBay** (scraping) - Real market prices from sold listings
5. **BrickLink** (scraping) - Final fallback for set info

## 💡 Tips

- **Retail Prices**: Best coverage from Brickset (mostly sets from 2010+)
- **Market Prices**: Brickset has current New/Used values for many sets
- **eBay Fallback**: For sets without Brickset prices, eBay provides real sold prices
- **Rate Limiting**: Script includes 1-second delays to respect websites
- **Large Collections**: Process 50-100 sets at a time for best results

## 📈 Example Output

```
Set Number | Name                    | Theme        | Retail | New   | Used | Sell Price
42096      | Porsche 911 RSR        | Technic      | $169.99| $157  | $93  | $69.75
60104      | Airport Terminal       | City         | $84.99 | $213  | $111 | $83.25
31033      | Vehicle Transporter    | Creator 3-in-1| -     | $25.54| $17.03| $12.77
```

## ⚙️ Advanced Options

### Custom Output File
```bash
python lego_lookup_simple.py sets.txt -o my_collection_2025.xlsx
```

### Sample File Included
```bash
python lego_lookup_simple.py sample_sets.txt
```

## 🛠️ Troubleshooting

### No prices found
- Some sets (especially older/rare ones) may not have market data
- Try getting API keys for better coverage
- eBay fallback works for most sets but estimates New/Used split

### Script is slow
- Normal! Includes rate limiting (1 sec per set)
- 21 sets takes ~30-60 seconds
- Respects website limits to avoid blocking

### Images not showing
- Ensure `Pillow` is installed: `pip install Pillow`
- Images embed automatically from Brickset/Rebrickable

## 📦 Requirements

- Python 3.7+
- Dependencies (auto-installed):
  - requests
  - beautifulsoup4
  - openpyxl
  - Pillow

## 🤝 Contributing

Contributions welcome! Feel free to:
- Report bugs
- Suggest features
- Submit pull requests

## ⚖️ Legal & Privacy

- ✅ Respects website terms of service with rate limiting
- ✅ For personal use
- ✅ No data stored or transmitted except output files
- ⚠️ Always verify critical data independently
- ℹ️ LEGO® is a trademark of the LEGO Group

## 📝 License

MIT License - See LICENSE file for details

## 🙏 Acknowledgments

Data sources:
- [Brickset](https://brickset.com) - Comprehensive LEGO database
- [Rebrickable](https://rebrickable.com) - LEGO parts and sets
- [BrickOwl](https://www.brickowl.com) - LEGO marketplace
- [eBay](https://www.ebay.com) - Market price data
- [BrickLink](https://www.bricklink.com) - LEGO marketplace

---

**Made with ❤️ for LEGO collectors and enthusiasts**
