# 🕷️ Web Scraper & Data Extractor

A state-of-the-art, highly visual desktop web scraping and data intelligence utility. Built with a sleek hybrid architecture combining **Python's** scraping libraries (`BeautifulSoup4`, `requests`, `openpyxl`) and a beautiful **Tailwind CSS & HTML5** interface via `pywebview`.

---

## ✨ Features

- **🔍 Auto-Scan Selector Discovery**:
  - Simply enter a target URL and hit **Scan Site**. The application downloads the markup, crawls the DOM structure, and dynamically populates clickable CSS selector pills (e.g., `.title`, `.price`, `h1`, `h2`) that you can add immediately.
  - **⚡ Add All Suggestions**: Generate a complete labeled extraction query in a single click (e.g., `.title` ➔ Title, `.price` ➔ Price).

- **🛡️ Stealth & Anti-Block Protections**:
  - **Stealth Mode**: Emulates modern desktop user agents and adds request-throttling delay timings to scrape safely and bypass crawler identification systems.

- **📦 Diverse File Output Formats**:
  - **JSON Data** (`.json`) ➔ Clean nested key-value objects.
  - **CSV (Comma Separated)** (`.csv`) ➔ Standard tabular data.
  - **Excel Worksheets** (`.xlsx`) ➔ **Beautifully-styled spreadsheets** featuring:
    - Custom frozen header rows for easy scrolling.
    - Deep Indigo theme styling (`#4F46E5` header fill with white bold text).
    - Perfect cell alignment, borders, and auto-adjusted column width formatting.

- **⚙️ Advanced Extraction Settings**:
  - **📷 Extract Images**: Downloads all page graphics and image files directly into a structured `scraped_images/` subdirectory.
  - **💻 Site Source Code**: Saves the raw HTML source markup as `site_source.html`.
  - **🗺️ Discover Sitemap**: Recursively scrapes sitemap structures (`sitemap.xml`, `sitemap_index.xml`) or extracts internal URLs, generating a list inside `discovered_urls.txt` and a formatted `discovered_pages.xlsx`.
  - **ℹ️ Site Intelligence Report**: Analyzes headers and elements to output server details and detect frameworks (like WordPress, React, Next.js, or Tailwind CSS) in `site_report.txt`.

- **💻 Embedded Logging Terminal**:
  - Track real-time progress and extraction milestones in the app's visual log dashboard.

---

## 🎨 Design & Visual Aesthetics

- **Outfit & Inter Typography**: Crisp sans-serif fonts for professional presentation.
- **Indigo & Emerald Accents**: Premium slate background matching gradient buttons and animated pills.
- **Glassmorphism Alert Windows**: Translucent backdrop blurs overlay toast success messages.
- **Smooth Micro-Animations**: Interactive hover expansions, pulsing start triggers, and sliding active progress bars.

---

## 🚀 Getting Started

### 📦 Running the Pre-compiled Executable (Windows)

We have bundled the ready-to-run application into a single portable binary:
1. Download **`Web_Scraper.exe`** from the repository.
2. Double-click to run! No Python or environment setups required.

> [!IMPORTANT]
> **Windows Defender SmartScreen Notice (False Positive):**
> Because this is a custom-compiled Python utility (`.exe` generated via PyInstaller) that is not signed with a commercial digital certificate, Windows Defender SmartScreen may display an *"Unrecognized App"* warning when you first launch it.
>
> **To bypass this and run the app safely:**
> 1. Click on the **"More info"** hyperlink in the blue popup window.
> 2. Click the **"Run anyway"** button that appears at the bottom.
> *(Rest assured, this utility is 100% open-source, self-contained, and contains absolutely no tracking or malware!)*

---

### 🛠️ Developer Setup & Running from Source

#### 1. Prerequisites
Make sure you have Python 3.8+ installed.

#### 2. Install Dependencies
Install the required packages using `pip`:
```bash
pip install pywebview requests beautifulsoup4 openpyxl pyinstaller
```

#### 3. Run the App
Launch the app from the terminal:
```bash
python web_scraper_gui.py
```

---

## 🏗️ How to Build/Compile the Executable

If you edit the source code and want to recompile the portable `.exe` file yourself, we use **PyInstaller**:

Run the following command in your terminal:
```bash
pyinstaller --onefile --noconsole --name "Web_Scraper" --icon="app_icon.ico" web_scraper_gui.py
```

### 📋 Spec File Configuration
Alternatively, you can build directly using the included `Web_Scraper.spec` file:
```bash
pyinstaller Web_Scraper.spec
```

The compiled output will be generated inside the `dist/` directory as `Web_Scraper.exe`.

---

## 📂 Project Structure

```
├── Web_Scraper.exe        # Pre-compiled, portable Windows executable (ready-to-run)
├── web_scraper_gui.py     # Core Python & HTML/CSS/Tailwind UI implementation
├── web_scraper.py         # Standard background scraper / CLI logic
├── assets_base64.py       # Embedded Base64 brand logos & graphic assets
├── app_icon.ico           # Application window and build icon
├── Web_Scraper.spec       # PyInstaller compilation specification
└── .gitignore             # Git exclusion rules
```

---

## 📜 License

Created with ❤️ by **DarkPlaying**. Free to use and distribute under the MIT License.
