import os
import json
import time
import requests
import webview
import tkinter as tk
from tkinter import filedialog
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import assets_base64

class WebScraperAPI:
    def __init__(self):
        self.window = None

    def select_folder(self):
        root = tk.Tk()
        root.withdraw()
        root.lift()
        root.attributes('-topmost', True)
        folder_path = filedialog.askdirectory(title='Select Destination Directory')
        root.destroy()
        return folder_path

    def open_folder(self, path):
        import subprocess
        folder = os.path.dirname(os.path.normpath(path))
        if os.name == 'nt':
            os.startfile(folder)
        elif os.name == 'posix':
            subprocess.call(['open', folder])

    def get_site_preview(self, url):
        try:
            if not url.startswith(('http://', 'https://')):
                url = 'https://' + url
            headers = {'User-Agent': 'Mozilla/5.0'}
            response = requests.get(url, headers=headers, timeout=10)
            soup = BeautifulSoup(response.text, 'html.parser')
            
            suggestions = set(['h1', 'h2', 'a', 'p'])
            classes = []
            for el in soup.find_all(class_=True):
                classes.extend(el['class'])
            
            from collections import Counter
            common_classes = [f".{c}" for c, count in Counter(classes).most_common(6)]
            suggestions.update(common_classes)
            return {"success": True, "suggestions": list(suggestions)}
        except Exception as e:
            return {"error": str(e)}

    def scrape_website(self, url, selectors_str, save_path, options):
        try:
            self._log(f"Connecting to host: {url}")
            if options.get("stealthMode"):
                self._log("Stealth Mode enabled. Emulating real user browser headers...")
                time.sleep(2)
            self._log("Downloading source markup...")
            
            if not url.startswith(('http://', 'https://')):
                url = 'https://' + url

            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
            }
            
            response = requests.get(url, headers=headers, timeout=30)
            soup = BeautifulSoup(response.text, 'html.parser')
            
            selector_pairs = []
            for item in selectors_str.split(','):
                if ':' in item:
                    label, sel = item.split(':', 1)
                    selector_pairs.append((label.strip(), sel.strip()))
                else:
                    s = item.strip()
                    clean_label = s.replace('.', '').replace('#', '').replace('-', ' ').title()
                    selector_pairs.append((clean_label, s))

            def is_real_content(text):
                garbage = ['skeleton', 'loading', 'placeholder']
                return not any(g in text.lower() for g in garbage)

            results_map = {}
            max_rows = 0
            for label, selector in selector_pairs:
                matches = []
                for el in soup.select(selector):
                    txt = el.get_text(strip=True)
                    if txt and is_real_content(txt):
                        matches.append(txt)
                results_map[label] = matches
                max_rows = max(max_rows, len(matches))

            if max_rows == 0:
                return {"error": "No real content found. Try different CSS selectors."}

            scraped_items = []
            for i in range(max_rows):
                row = {}
                for label, _ in selector_pairs:
                    row[label] = results_map[label][i] if i < len(results_map[label]) else ""
                scraped_items.append(row)

            # Extract Images
            base_dir = os.path.dirname(save_path)
            if options.get('extractImages'):
                self._log("Extracting site images...")
                img_dir = os.path.join(base_dir, 'scraped_images')
                os.makedirs(img_dir, exist_ok=True)
                for img in soup.find_all('img', src=True):
                    try:
                        src = img['src']
                        if src.startswith('//'): src = 'https:' + src
                        elif src.startswith('/'): src = f"{url.rstrip('/')}{src}"
                        elif not src.startswith('http'): src = f"{url.rstrip('/')}/{src}"
                        
                        img_res = requests.get(src, headers=headers, timeout=5, stream=True)
                        if img_res.status_code == 200:
                            img_name = src.split('/')[-1].split('?')[0] or f"img_{int(time.time())}.png"
                            with open(os.path.join(img_dir, img_name), 'wb') as f:
                                for chunk in img_res.iter_content(1024):
                                    f.write(chunk)
                    except: continue

            # Download Raw source HTML
            if options.get('downloadSource'):
                self._log("Downloading source HTML code...")
                with open(os.path.join(base_dir, 'site_source.html'), 'w', encoding='utf-8') as f:
                    f.write(response.text)

            # Discover Sitemap & Sub-URLs
            if options.get('downloadSitemap'):
                self._log("Crawling site links and discovering sitemaps...")
                all_discovered_urls = set()
                
                def fetch_urls_from_sitemap(s_url):
                    try:
                        s_res = requests.get(s_url, headers=headers, timeout=5)
                        if s_res.status_code == 200:
                            import re
                            locs = re.findall(r'<loc>(.*?)</loc>', s_res.text)
                            for loc in locs:
                                if loc.endswith('.xml'):
                                    fetch_urls_from_sitemap(loc)
                                else:
                                    all_discovered_urls.add(loc)
                    except: pass

                sitemap_seeds = [f"{url.rstrip('/')}/sitemap.xml", f"{url.rstrip('/')}/sitemap_index.xml"]
                for seed in sitemap_seeds:
                    fetch_urls_from_sitemap(seed)
                
                if not all_discovered_urls:
                    for a in soup.find_all('a', href=True):
                        href = a['href']
                        if href.startswith('/'): all_discovered_urls.add(f"{url.rstrip('/')}{href}")
                        elif url in href: all_discovered_urls.add(href)
                
                if all_discovered_urls:
                    sorted_urls = sorted(list(all_discovered_urls))
                    with open(os.path.join(base_dir, 'discovered_urls.txt'), 'w', encoding='utf-8') as f:
                        f.write("\n".join(sorted_urls))
                    
                    # Create discovered_pages.xlsx
                    disco_path = os.path.join(base_dir, 'discovered_pages.xlsx')
                    disco_wb = openpyxl.Workbook()
                    disco_ws = disco_wb.active
                    disco_ws.title = "Discovered Pages"
                    disco_ws.append(["Discovered URL"])
                    header_style = Font(bold=True, color="FFFFFF")
                    header_fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
                    disco_ws.column_dimensions['A'].width = 80
                    cell = disco_ws['A1']
                    cell.font, cell.fill, cell.alignment = header_style, header_fill, Alignment(horizontal='center')
                    for url_item in sorted_urls:
                        disco_ws.append([url_item])
                    disco_ws.freeze_panes = 'A2'
                    disco_wb.save(disco_path)

            # Site Intel Report
            if options.get('downloadAbout'):
                self._log("Compiling Site Intelligence Report...")
                techs = []
                if 'wp-content' in response.text: techs.append("WordPress")
                if 'react' in response.text.lower(): techs.append("React")
                if 'next' in response.text.lower(): techs.append("Next.js")
                if 'tailwind' in response.text.lower(): techs.append("Tailwind CSS")
                
                server = response.headers.get('Server', 'Unknown')
                about_content = f"""SITE INTELLIGENCE REPORT
------------------------
Target URL: {url}
Server Tech: {server}
Detected Tech Stack: {', '.join(techs) if techs else 'Proprietary / Hidden'}
Status: {response.status_code}
Response Time: {response.elapsed.total_seconds()}s
Security: {'HTTPS' if url.startswith('https') else 'HTTP (Unsecured)'}
"""
                with open(os.path.join(base_dir, 'site_report.txt'), 'w', encoding='utf-8') as f:
                    f.write(about_content)

            # Format Main Data
            if save_path.endswith('.xlsx'):
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Scraped Data"
                headers = list(scraped_items[0].keys())
                ws.append(headers)
                
                header_font = Font(bold=True, color="FFFFFF")
                header_fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
                header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell_align = Alignment(horizontal='left', vertical='top', wrap_text=True)
                thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
                
                for col_idx in range(1, len(headers) + 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.font, cell.fill, cell.alignment, cell.border = header_font, header_fill, header_align, thin_border
                    col_letter = chr(64 + col_idx) if col_idx <= 26 else f"{chr(64 + col_idx // 26)}{chr(64 + col_idx % 26)}"
                    ws.column_dimensions[col_letter].width = 25
                    
                for row_idx, item in enumerate(scraped_items, 2):
                    row_vals = [item.get(h, "") for h in headers]
                    ws.append(row_vals)
                    for col_idx in range(1, len(headers) + 1):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        cell.alignment, cell.border = cell_align, thin_border
                        
                ws.freeze_panes = 'A2'
                wb.save(save_path)
            elif save_path.endswith('.json'):
                with open(save_path, 'w', encoding='utf-8') as f:
                    json.dump(scraped_items, f, indent=4)
            else:
                import csv
                keys = scraped_items[0].keys()
                with open(save_path, 'w', newline='', encoding='utf-8-sig') as f:
                    writer = csv.DictWriter(f, fieldnames=keys)
                    writer.writeheader()
                    writer.writerows(scraped_items)

            self._log(f"SUCCESS: Data successfully saved to {save_path}!")
            return {"success": True, "message": f"Deep Intel completed. Found {len(scraped_items)} items.", "saved_path": save_path, "count": len(scraped_items)}
        except Exception as e:
            self._log(f"Error: {str(e)}")
            return {"error": str(e)}

    def _log(self, text):
        if self.window:
            escaped = json.dumps(text)
            self.window.evaluate_js(f"addLog({escaped});")

html_content = """
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>Web Scraping & Data Extraction</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <script>
        tailwind.config = {
            darkMode: 'class'
        }
    </script>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;855&display=swap" rel="stylesheet">
    <style>
        body {
            font-family: 'Inter', sans-serif;
            user-select: none;
        }
        ::-webkit-scrollbar {
            width: 6px;
        }
        ::-webkit-scrollbar-track {
            background: rgba(0,0,0,0.03);
        }
        .dark ::-webkit-scrollbar-track {
            background: #1e293b;
        }
        ::-webkit-scrollbar-thumb {
            background: #d1d5db;
            border-radius: 4px;
        }
        .dark ::-webkit-scrollbar-thumb {
            background: #475569;
        }
        @keyframes pulse-slow {
            0%, 100% { opacity: 1; transform: scale(1); }
            50% { opacity: 0.9; transform: scale(0.99); }
        }
        .pulse-btn {
            animation: pulse-slow 3s infinite ease-in-out;
        }
    </style>
</head>
<body class="bg-[#f8fafc] dark:bg-[#0f172a] text-slate-800 dark:text-slate-100 p-6 flex flex-col h-screen overflow-hidden transition-colors duration-300">
    <!-- Top Bar Navigation/Header -->
    <div class="flex items-center justify-between pb-4 mb-4 border-b border-slate-200 dark:border-slate-800">
        <div class="flex items-center gap-3">
            <div class="w-12 h-12 rounded-2xl overflow-hidden flex items-center justify-center bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 transition-colors duration-300">
                <img id="appLogo" src="" class="w-11 h-11 object-contain transition-opacity duration-300" alt="Sanjay M Logo" />
            </div>
            <div>
                <h1 class="text-lg font-bold text-slate-900 dark:text-white tracking-tight">Web Scraping & Data Extraction</h1>
                <p class="text-xs text-slate-550 dark:text-slate-400">Extract clean, structured data with AI suggestions.</p>
            </div>
        </div>
        <!-- Theme Toggle Switch -->
        <button onclick="toggleTheme()" class="p-2.5 rounded-2xl bg-white dark:bg-slate-800 text-slate-550 dark:text-slate-400 border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-700 transition-all active:scale-95 shadow-sm">
            <span id="themeIcon" class="text-base">☀️</span>
        </button>
    </div>

    <!-- Main Grid Workspace -->
    <div class="flex-1 grid grid-cols-3 gap-6 overflow-hidden">
        <!-- Left Panel: Parameter Controls (2/3 width) -->
        <div class="col-span-2 flex flex-col space-y-4 overflow-y-auto pr-1">
            <div class="bg-white dark:bg-slate-800/40 border border-slate-200 dark:border-slate-700/60 rounded-3xl p-5 space-y-4 shadow-sm dark:shadow-none transition-all">
                <!-- Target URL -->
                <div class="space-y-2">
                    <label class="text-xs font-semibold text-slate-700 dark:text-slate-300">Target URL</label>
                    <div class="flex gap-2">
                        <div class="relative flex-1">
                            <span class="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 text-sm">🌐</span>
                            <input id="targetUrl" type="text" value="tailadmin.com" placeholder="e.g. youtube.com or amazon.in" 
                                   class="w-full text-xs bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-2xl pl-10 pr-4 py-3 text-slate-750 dark:text-slate-300 outline-none placeholder-slate-400 dark:placeholder-slate-500 focus:ring-2 focus:ring-teal-500/20 transition-all">
                        </div>
                        <button id="scanBtn" onclick="scanSite()" class="flex items-center gap-1.5 bg-slate-100 hover:bg-slate-200 dark:bg-slate-700 dark:hover:bg-slate-600 px-5 rounded-2xl text-slate-700 dark:text-white text-xs font-semibold transition-all active:scale-95">
                            🔍 Scan Site
                        </button>
                    </div>
                </div>

                <!-- Progress Bar Container (Hidden by default) -->
                <div id="progressContainer" class="hidden p-4 bg-slate-50 dark:bg-slate-900/50 border border-slate-200 dark:border-slate-800 rounded-2xl space-y-2 animate-in fade-in">
                    <div class="flex justify-between items-center text-xs font-semibold text-slate-600 dark:text-slate-400">
                        <span id="progressLabel">Scanning Site Structure...</span>
                        <span id="progressPercent">26%</span>
                    </div>
                    <div class="w-full bg-slate-200 dark:bg-slate-800 h-2.5 rounded-full overflow-hidden">
                        <div id="progressBar" class="bg-gradient-to-r from-teal-500 to-indigo-600 h-full rounded-full transition-all duration-300" style="width: 26%;"></div>
                    </div>
                </div>

                <!-- CSS Selectors to Extract -->
                <div class="space-y-2">
                    <div class="flex justify-between items-center">
                        <label class="text-xs font-semibold text-slate-700 dark:text-slate-300">CSS Selectors to Extract</label>
                        <button id="addAllBtn" onclick="addAllSuggestions()" class="hidden text-[10px] bg-teal-500 hover:bg-teal-600 text-white px-2.5 py-1 rounded-md font-bold transition-all active:scale-95">
                            + Add All Suggestions
                        </button>
                    </div>
                    <input id="selectors" type="text" placeholder="Click suggestions below or type e.g. .title, .price" 
                           class="w-full text-xs bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-2xl px-4 py-3 text-slate-750 dark:text-slate-300 outline-none placeholder-slate-400 dark:placeholder-slate-500 focus:ring-2 focus:ring-teal-500/20 transition-all">
                    
                    <!-- Suggested selector pills -->
                    <div id="suggestionsBox" class="flex flex-wrap gap-2 pt-1">
                        <p class="text-[10px] text-slate-400 italic">Click "Scan Site" to see common selectors from the page.</p>
                    </div>
                </div>

                <!-- Format and Destination folder path -->
                <div class="grid grid-cols-2 gap-4">
                    <div class="space-y-2">
                        <label class="text-xs font-semibold text-slate-700 dark:text-slate-300">Output Format</label>
                        <select id="formatSelect" class="w-full text-xs bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-2xl px-4 py-3 text-slate-750 dark:text-slate-300 outline-none transition-all font-medium">
                            <option value="json">JSON Data (.json)</option>
                            <option value="xlsx">Excel Worksheet (.xlsx)</option>
                            <option value="csv">CSV (Comma Separated)</option>
                        </select>
                    </div>
                    <div class="space-y-2">
                        <label class="text-xs font-semibold text-slate-700 dark:text-slate-300">Destination Directory</label>
                        <div class="flex gap-2">
                            <input id="destinationPath" type="text" readonly placeholder="Select output location..." value="C:/Users/Sanjay/Downloads"
                                   class="flex-1 text-xs bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-2xl px-4 py-3 text-slate-750 dark:text-slate-300 outline-none placeholder-slate-400 cursor-not-allowed overflow-hidden text-ellipsis whitespace-nowrap">
                            <button onclick="browseDestination()" class="p-3 bg-slate-100 hover:bg-slate-200 dark:bg-slate-700 dark:hover:bg-slate-600 rounded-2xl text-slate-600 dark:text-slate-300 transition-colors shadow-sm active:scale-95">
                                📂
                            </button>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Start Action Button -->
            <div id="btnContainer">
                <button id="runBtn" onclick="runScraping()" class="pulse-btn w-full bg-gradient-to-r from-teal-500 to-emerald-500 hover:from-teal-600 hover:to-emerald-600 text-white font-bold py-3.5 rounded-2xl transition-all duration-300 shadow-xl shadow-teal-500/10 hover:shadow-teal-500/20 active:scale-[0.98] text-xs flex items-center justify-center gap-2">
                    ▶ Start Scraper
                </button>
            </div>
        </div>

        <!-- Right Panel: Advanced Checkboxes (1/3 width) -->
        <div class="col-span-1 flex flex-col space-y-4 overflow-y-auto pl-1">
            <div class="bg-white dark:bg-slate-800/40 border border-slate-200 dark:border-slate-700/60 rounded-3xl p-5 space-y-4 shadow-sm dark:shadow-none transition-all h-full flex flex-col">
                <div class="flex items-center gap-2 pb-2 border-b border-slate-100 dark:border-slate-800">
                    <span class="text-sm">⚙️</span>
                    <label class="text-xs font-bold text-slate-900 dark:text-white uppercase tracking-wider">Advanced Extraction</label>
                </div>
                
                <div class="flex-1 space-y-3 pt-2">
                    <label class="flex items-center gap-3 p-3 rounded-2xl border border-slate-100 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-900/50 cursor-pointer transition-all group select-none">
                        <input type="checkbox" id="stealthMode" checked class="w-4 h-4 rounded text-teal-600 border-slate-350 dark:border-slate-700 focus:ring-teal-500">
                        <div class="flex-1">
                            <div class="flex items-center gap-1.5 text-xs font-semibold text-slate-700 dark:text-slate-200">
                                🛡️ Stealth Mode
                            </div>
                        </div>
                    </label>

                    <label class="flex items-center gap-3 p-3 rounded-2xl border border-slate-100 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-900/50 cursor-pointer transition-all group select-none">
                        <input type="checkbox" id="extractImages" class="w-4 h-4 rounded text-teal-600 border-slate-350 dark:border-slate-700 focus:ring-teal-500">
                        <div class="flex-1">
                            <div class="flex items-center gap-1.5 text-xs font-semibold text-slate-700 dark:text-slate-200">
                                📷 Extract Images
                            </div>
                        </div>
                    </label>

                    <label class="flex items-center gap-3 p-3 rounded-2xl border border-slate-100 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-900/50 cursor-pointer transition-all group select-none">
                        <input type="checkbox" id="downloadSource" class="w-4 h-4 rounded text-teal-600 border-slate-350 dark:border-slate-700 focus:ring-teal-500">
                        <div class="flex-1">
                            <div class="flex items-center gap-1.5 text-xs font-semibold text-slate-700 dark:text-slate-200">
                                💻 Site Source Code
                            </div>
                        </div>
                    </label>

                    <label class="flex items-center gap-3 p-3 rounded-2xl border border-slate-100 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-900/50 cursor-pointer transition-all group select-none">
                        <input type="checkbox" id="downloadSitemap" class="w-4 h-4 rounded text-teal-600 border-slate-350 dark:border-slate-700 focus:ring-teal-500">
                        <div class="flex-1">
                            <div class="flex items-center gap-1.5 text-xs font-semibold text-slate-700 dark:text-slate-200">
                                🗺️ Discover Sitemap
                            </div>
                        </div>
                    </label>

                    <label class="flex items-center gap-3 p-3 rounded-2xl border border-slate-100 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-900/50 cursor-pointer transition-all group select-none">
                        <input type="checkbox" id="downloadAbout" checked class="w-4 h-4 rounded text-teal-600 border-slate-350 dark:border-slate-700 focus:ring-teal-500">
                        <div class="flex-1">
                            <div class="flex items-center gap-1.5 text-xs font-semibold text-slate-700 dark:text-slate-200">
                                ℹ️ Site Intel Report
                            </div>
                        </div>
                    </label>
                </div>
            </div>
        </div>
    </div>

    <!-- Real-time Console Log Area -->
    <div class="mt-4 flex flex-col h-28 shrink-0">
        <label class="text-[10px] font-extrabold uppercase tracking-wider text-slate-455 dark:text-slate-500 mb-1">Real-time Execution Logs</label>
        <div id="logs" class="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-3 font-mono text-[10px] text-slate-700 dark:text-teal-400 overflow-y-auto space-y-1 shadow-sm dark:shadow-inner h-full transition-colors duration-300">
            <div class="text-slate-400 dark:text-slate-500">[System] Ready. Configure parameters to start scraper.</div>
        </div>
    </div>

    <!-- Beautiful Dialog Modal Overlay (Matches React alert) -->
    <div id="dialogOverlay" class="fixed inset-0 bg-slate-900/40 dark:bg-slate-950/60 backdrop-blur-sm z-50 flex items-center justify-center hidden opacity-0 transition-opacity duration-300">
        <div id="toastAlert" class="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-3xl p-6 shadow-2xl transition-all duration-300 scale-90 max-w-sm w-full mx-4">
            <div class="flex items-start gap-4">
                <div id="toastIcon" class="w-12 h-12 bg-teal-50 dark:bg-teal-500/10 text-teal-600 dark:text-teal-400 rounded-2xl text-2xl shrink-0 flex items-center justify-center font-bold">
                    ✔️
                </div>
                <div class="flex-1 min-w-0">
                    <div class="flex items-center justify-between">
                        <h3 class="text-sm font-bold text-slate-900 dark:text-white truncate">Deep Intel Completed</h3>
                        <button onclick="hideToast()" class="text-slate-400 hover:text-slate-600 dark:hover:text-slate-300 text-sm font-bold">✕</button>
                    </div>
                    <p id="toastMsg" class="text-xs text-slate-550 dark:text-slate-400 leading-relaxed mt-1.5">Deep Intel completed. Found 147 items.</p>
                    
                    <div id="toastActionContainer" class="mt-4 flex gap-2">
                        <!-- Buttons injected dynamically -->
                    </div>
                </div>
            </div>
        </div>
    </div>

    <script>
        let isDark = false;
        let siteSuggestions = [];
        let progressInterval;
        let lastSavedPath = "";

        function updateLogo() {
            const logoImg = document.getElementById('appLogo');
            if (logoImg) {
                logoImg.src = isDark ? window.LOGO_DARK : window.LOGO_LIGHT;
            }
        }

        function toggleTheme() {
            isDark = !isDark;
            const root = document.documentElement;
            const themeIcon = document.getElementById('themeIcon');
            
            if (isDark) {
                root.classList.add('dark');
                themeIcon.innerHTML = '🌙';
            } else {
                root.classList.remove('dark');
                themeIcon.innerHTML = '☀️';
            }
            updateLogo();
        }

        // Initialize logo on load
        setTimeout(updateLogo, 50);

        function browseDestination() {
            pywebview.api.select_folder().then(path => {
                if (path) {
                    document.getElementById('destinationPath').value = path;
                    addLog("Destination directory set: " + path);
                }
            });
        }

        function triggerProgress(labelStr) {
            clearInterval(progressInterval);
            const container = document.getElementById('progressContainer');
            const labelEl = document.getElementById('progressLabel');
            const percentEl = document.getElementById('progressPercent');
            const barEl = document.getElementById('progressBar');
            
            container.classList.remove('hidden');
            labelEl.innerText = labelStr;
            
            let val = 0;
            percentEl.innerText = "0%";
            barEl.style.width = "0%";

            progressInterval = setInterval(() => {
                val += (95 - val) * 0.15;
                if (val >= 94) {
                    val = 94;
                }
                const rounded = Math.round(val);
                percentEl.innerText = rounded + "%";
                barEl.style.width = rounded + "%";
            }, 300);
        }

        function completeProgress() {
            clearInterval(progressInterval);
            const percentEl = document.getElementById('progressPercent');
            const barEl = document.getElementById('progressBar');
            percentEl.innerText = "100%";
            barEl.style.width = "100%";

            setTimeout(() => {
                document.getElementById('progressContainer').classList.add('hidden');
            }, 1000);
        }

        function showToast(title, body, savedPath, isError = false) {
            const overlay = document.getElementById('dialogOverlay');
            const toast = document.getElementById('toastAlert');
            const toastMsg = document.getElementById('toastMsg');
            const titleEl = toast.querySelector('h3');
            const iconEl = document.getElementById('toastIcon');
            
            titleEl.innerText = title;
            toastMsg.innerText = body;
            
            if (isError) {
                iconEl.innerHTML = '✕';
                iconEl.className = 'w-12 h-12 bg-red-50 dark:bg-red-500/10 text-red-600 dark:text-red-400 rounded-2xl text-2xl shrink-0 flex items-center justify-center font-bold';
            } else {
                iconEl.innerHTML = '✔️';
                iconEl.className = 'w-12 h-12 bg-teal-50 dark:bg-teal-500/10 text-teal-650 dark:text-teal-400 rounded-2xl text-2xl shrink-0 flex items-center justify-center font-bold';
            }
            
            const actionContainer = document.getElementById('toastActionContainer');
            if (savedPath) {
                lastSavedPath = savedPath;
                actionContainer.innerHTML = `
                    <button onclick="openFolderLocally()" class="w-full bg-teal-500 hover:bg-teal-650 text-white text-[11px] font-bold py-2 px-4 rounded-xl transition-all active:scale-95 flex items-center justify-center gap-1.5 shadow-md shadow-teal-500/20">
                        📂 Open Folder
                    </button>
                `;
            } else {
                actionContainer.innerHTML = '';
            }
            
            overlay.classList.remove('hidden');
            setTimeout(() => {
                overlay.classList.remove('opacity-0');
                toast.classList.remove('scale-90');
                toast.classList.add('scale-100');
            }, 50);
        }
        
        function hideToast() {
            const overlay = document.getElementById('dialogOverlay');
            const toast = document.getElementById('toastAlert');
            
            overlay.classList.add('opacity-0');
            toast.classList.remove('scale-100');
            toast.classList.add('scale-90');
            
            setTimeout(() => {
                overlay.classList.add('hidden');
            }, 300);
        }

        function openFolderLocally() {
            if (lastSavedPath) {
                pywebview.api.open_folder(lastSavedPath);
            }
            hideToast();
        }

        function scanSite() {
            const url = document.getElementById('targetUrl').value;
            if (!url) {
                alert("Please enter a target URL first.");
                return;
            }

            const scanBtn = document.getElementById('scanBtn');
            scanBtn.disabled = true;
            scanBtn.innerHTML = "Scanning...";
            
            triggerProgress("Scanning Site Structure...");
            addLog("Scanning HTML document structure for CSS selectors...");

            pywebview.api.get_site_preview(url).then(res => {
                scanBtn.disabled = false;
                scanBtn.innerHTML = "🔍 Scan Site";
                completeProgress();

                if (res.success && res.suggestions) {
                    siteSuggestions = res.suggestions;
                    renderSuggestions();
                    addLog("SUCCESS: Scanned successfully. Found " + res.suggestions.length + " interesting selectors!");
                    showToast("Deep Intel Completed", "Found " + res.suggestions.length + " common CSS selectors!");
                } else {
                    addLog("FAILED to scan: " + (res.error || "Unknown error"));
                    showToast("Scan Failed", res.error || "Failed to scan site");
                }
            });
        }

        function renderSuggestions() {
            const container = document.getElementById('suggestionsBox');
            const addAllBtn = document.getElementById('addAllBtn');
            if (siteSuggestions.length === 0) {
                container.innerHTML = `<p class="text-[10px] text-slate-400 italic">Click "Scan Site" to see common selectors from the page.</p>`;
                addAllBtn.classList.add('hidden');
                return;
            }

            addAllBtn.classList.remove('hidden');
            let html = '';
            siteSuggestions.forEach(s => {
                html += `
                    <button onclick="addSelector('${s}')" class="px-2.5 py-1 bg-teal-50 dark:bg-teal-500/10 text-teal-700 dark:text-teal-400 text-[10px] font-semibold rounded-full border border-teal-100 dark:border-teal-100/20 hover:bg-teal-100 dark:hover:bg-teal-500/20 transition-all active:scale-90">${s}</button>
                `;
            });
            container.innerHTML = html;
        }

        function addSelector(s) {
            const input = document.getElementById('selectors');
            const current = input.value.split(',').map(item => item.trim()).filter(item => item !== '');
            if (!current.includes(s)) {
                current.push(s);
                input.value = current.join(', ');
            }
        }

        function addAllSuggestions() {
            const input = document.getElementById('selectors');
            const labeled = siteSuggestions.map(s => {
                const label = s.replace('.', '').replace('#', '').replace('-', ' ').replace(/^\w/, (c) => c.toUpperCase());
                return `${label}: ${s}`;
            });
            input.value = labeled.join(', ');
            addLog("Added all suggestions with automatic labels!");
            showToast("Deep Intel Completed", "Added all suggestions with automatic labels!");
        }

        function addLog(text) {
            const logsDiv = document.getElementById('logs');
            const time = new Date().toLocaleTimeString();
            const logItem = document.createElement('div');
            logItem.className = 'flex gap-2';
            logItem.innerHTML = `<span class="text-slate-400 dark:text-slate-655">[${time}]</span> <span class="text-teal-650 dark:text-emerald-400 font-medium">${text}</span>`;
            logsDiv.appendChild(logItem);
            logsDiv.scrollTop = logsDiv.scrollHeight;
        }

        function resetScraper() {
            const btnContainer = document.getElementById('btnContainer');
            btnContainer.innerHTML = `
                <button id="runBtn" onclick="runScraping()" class="pulse-btn w-full bg-gradient-to-r from-teal-500 to-emerald-500 hover:from-teal-600 hover:to-emerald-600 text-white font-bold py-3.5 rounded-2xl transition-all duration-300 shadow-xl shadow-teal-500/10 hover:shadow-teal-500/20 active:scale-[0.98] text-xs flex items-center justify-center gap-2">
                    ▶ Start Scraper
                </button>
            `;
            addLog("Scraper parameters reset. Ready for next extraction.");
        }

        function runScraping() {
            const url = document.getElementById('targetUrl').value;
            const selectors = document.getElementById('selectors').value;
            const dest = document.getElementById('destinationPath').value;

            if (!url) {
                showToast("Validation Error", "Please enter a target website URL first.", null, true);
                return;
            }
            if (!selectors || selectors.trim() === "") {
                showToast("Validation Error", "Please specify at least one CSS selector to extract (e.g. h1, .title).", null, true);
                return;
            }
            if (!dest) {
                showToast("Validation Error", "Please select a destination folder first.", null, true);
                return;
            }

            const optStealth = document.getElementById('stealthMode').checked;
            const optImages = document.getElementById('extractImages').checked;
            const optSource = document.getElementById('downloadSource').checked;
            const optSitemap = document.getElementById('downloadSitemap').checked;
            const optAbout = document.getElementById('downloadAbout').checked;

            const options = {
                stealthMode: optStealth,
                extractImages: optImages,
                downloadSource: optSource,
                downloadSitemap: optSitemap,
                downloadAbout: optAbout
            };

            const format = document.getElementById('formatSelect').value;
            const randomName = "scraped_data_" + Math.floor(1000 + Math.random() * 9000);
            const savePath = (dest + "/" + randomName + "." + format).replace(/\\\\/g, "/");

            const runBtn = document.getElementById('runBtn');
            runBtn.disabled = true;
            runBtn.innerHTML = "⚡ SCRAPING WEBSITE...";
            
            triggerProgress("Extracting Deep Intel Data...");

            pywebview.api.scrape_website(url, selectors, savePath, options).then(res => {
                completeProgress();
                
                if (res.success && !res.error) {
                    const count = res.count || 0;
                    showToast("Deep Intel Completed", "Deep Intel completed. Found " + count + " items.", res.saved_path, false);
                    
                    // Replace action button with Scrape Again
                    const btnContainer = document.getElementById('btnContainer');
                    btnContainer.innerHTML = `
                        <button id="runBtn" onclick="resetScraper()" class="w-full bg-slate-200 dark:bg-slate-700 hover:bg-slate-350 dark:hover:bg-slate-600 text-slate-800 dark:text-slate-200 font-bold py-3.5 rounded-2xl transition-all duration-300 text-xs flex items-center justify-center gap-2">
                            ✔️ Scrape Again
                        </button>
                    `;
                } else {
                    showToast("Extraction Error", res.error || "Unknown extraction error", null, true);
                    runBtn.disabled = false;
                    runBtn.innerHTML = "▶ Start Scraper";
                }
            });
        }
    </script>
</body>
</html>
"""

if __name__ == "__main__":
    api = WebScraperAPI()
    
    logo_script = f"""
    <script>
        window.LOGO_LIGHT = "{assets_base64.LOGO_LIGHT}";
        window.LOGO_DARK = "{assets_base64.LOGO_DARK}";
    </script>
    """
    injected_html = html_content.replace("<head>", f"<head>{logo_script}")

    window = webview.create_window(
        title="Web Scraping & Data Extraction Utility",
        html=injected_html,
        js_api=api,
        width=950,
        height=660,
        resizable=False,
        background_color="#0f172a"
    )
    api.window = window
    webview.start()
