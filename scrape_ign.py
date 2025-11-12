import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from bs4 import BeautifulSoup
import os
import re
import json
from urllib.parse import urljoin, quote
import time
from tqdm import tqdm
import requests

# Konfiguration
EXCEL_FILE = "input.xlsx"
OUTPUT_EXCEL_FILE = "output.xlsx"
IMG_DIR = "img"
BASE_URL = "https://www.ign.com"

# Erstelle img Ordner falls nicht vorhanden
os.makedirs(IMG_DIR, exist_ok=True)


def log(message):
    """Schreibt eine Nachricht ohne die Progress Bar zu stören."""
    tqdm.write(str(message))


def normalize_name(name):
    """Normalisiert einen Namen für Vergleichszwecke"""
    # Entferne Sonderzeichen, normalisiere Leerzeichen, konvertiere zu Kleinbuchstaben
    normalized = re.sub(r'[^\w\s]', '', str(name).lower())
    normalized = re.sub(r'\s+', ' ', normalized).strip()
    return normalized


def calculate_match_score(search_name, result_name):
    """Berechnet einen Match-Score zwischen Suchname und Ergebnisname"""
    search_norm = normalize_name(search_name)
    result_norm = normalize_name(result_name)
    
    # Exakte Übereinstimmung (nach Normalisierung)
    if search_norm == result_norm:
        return 100
    
    # Prüfe ob Suchname vollständig im Ergebnis enthalten ist
    if search_norm in result_norm:
        # Je kürzer das Ergebnis im Verhältnis zum Suchnamen, desto besser
        ratio = len(search_norm) / len(result_norm) if result_norm else 0
        return 80 + (ratio * 20)
    
    # Prüfe ob Ergebnisname vollständig im Suchnamen enthalten ist
    if result_norm in search_norm:
        ratio = len(result_norm) / len(search_norm) if search_norm else 0
        return 60 + (ratio * 20)
    
    # Berechne gemeinsame Wörter
    search_words = set(search_norm.split())
    result_words = set(result_norm.split())
    
    if not search_words or not result_words:
        return 0
    
    common_words = search_words.intersection(result_words)
    if common_words:
        # Score basierend auf Anteil gemeinsamer Wörter
        word_ratio = len(common_words) / max(len(search_words), len(result_words))
        return int(40 * word_ratio)
    
    return 0


def init_driver():
    """Initialisiert den Selenium WebDriver"""
    chrome_options = Options()
    chrome_options.add_argument('--headless=new')  # Neuer Headless-Modus
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_argument('--disable-extensions')
    chrome_options.add_argument('--disable-logging')
    chrome_options.add_argument('--log-level=3')  # Nur kritische Fehler
    chrome_options.add_argument('--disable-infobars')
    chrome_options.add_argument('--disable-notifications')
    chrome_options.add_experimental_option('excludeSwitches', ['enable-logging', 'enable-automation'])
    chrome_options.add_experimental_option('useAutomationExtension', False)
    chrome_options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
    
    # Unterdrücke Chrome-Logging
    chrome_options.add_argument('--disable-logging')
    chrome_options.add_argument('--silent')
    chrome_options.add_argument('--disable-logging')
    
    try:
        driver = webdriver.Chrome(options=chrome_options)
        # Entferne webdriver Flag
        driver.execute_cdp_cmd('Page.addScriptToEvaluateOnNewDocument', {
            'source': '''
                Object.defineProperty(navigator, 'webdriver', {
                    get: () => undefined
                })
            '''
        })
        return driver
    except Exception as e:
        log(f"Fehler beim Initialisieren des WebDrivers: {e}")
        log("Stelle sicher, dass ChromeDriver installiert ist.")
        return None


def search_game(driver, game_name):
    """Sucht nach einem Spiel auf IGN und findet das beste Match"""
    try:
        # Versuche direkte URL-Suche zuerst (IGN hat oft direkte URLs)
        # Konvertiere Spielname zu URL-Format
        url_safe_name = re.sub(r'[^\w\s-]', '', game_name).strip()
        url_safe_name = re.sub(r'[-\s]+', '-', url_safe_name).lower()
        
        # Versuche direkte URL
        direct_urls = [
            f"{BASE_URL}/games/{url_safe_name}",
            f"{BASE_URL}/games/{url_safe_name.lower()}",
        ]
        
        for direct_url in direct_urls:
            try:
                driver.get(direct_url)
                time.sleep(2)
                # Prüfe ob Seite existiert (nicht 404)
                if "404" not in driver.title.lower() and "not found" not in driver.page_source.lower():
                    # Validiere den Titel der Seite
                    page_title = driver.title
                    page_source = driver.page_source
                    soup_check = BeautifulSoup(page_source, 'html.parser')
                    
                    # Suche nach dem Haupttitel auf der Seite
                    h1_title = soup_check.find('h1')
                    title_text = h1_title.get_text(strip=True) if h1_title else page_title
                    
                    # Berechne Match-Score für Validierung
                    validation_score = calculate_match_score(game_name, title_text)
                    if validation_score >= 40:  # Mindest-Score für Akzeptanz
                        log(f"  Direkte URL gefunden: {direct_url}")
                        log(f"  Titel validiert: '{title_text}' (Score: {validation_score})")
                        return direct_url
                    else:
                        log(f"  Direkte URL gefunden, aber Titel stimmt nicht überein: '{title_text}' (Score: {validation_score})")
            except:
                continue
        
        # Falls direkte URL nicht funktioniert, verwende Suchfunktion
        search_url = f"{BASE_URL}/search?q={quote(game_name)}"
        driver.get(search_url)
        time.sleep(3)  # Warte auf Seitenladung
        
        # Versuche Cookie-Banner oder Popups zu schließen
        try:
            # Häufige Cookie-Banner Selektoren
            cookie_selectors = [
                "button[id*='accept']",
                "button[class*='accept']",
                "button[class*='cookie']",
                ".cookie-consent button",
                "#onetrust-accept-btn-handler",
                "button:contains('Accept')",
            ]
            for selector in cookie_selectors:
                try:
                    cookie_button = driver.find_element(By.CSS_SELECTOR, selector)
                    if cookie_button.is_displayed():
                        cookie_button.click()
                        time.sleep(1)
                        break
                except:
                    continue
        except:
            pass
        
        # Warte auf Suchergebnisse
        time.sleep(4)  # Mehr Zeit für JavaScript-Laden
        
        # Hole den Seitenquelltext nach JavaScript-Ausführung
        page_source = driver.page_source
        soup = BeautifulSoup(page_source, 'html.parser')
        
        # Suche nach Spiel-Links in den Suchergebnissen
        # IGN verwendet verschiedene Link-Formate
        game_links = soup.find_all('a', href=re.compile(r'/games/|/reviews/'))
        
        if not game_links:
            # Alternative: Suche nach allen Links die zu Spielen führen könnten
            all_links = soup.find_all('a', href=True)
            for link in all_links:
                href = link.get('href', '')
                if '/games/' in href.lower() or '/reviews/' in href.lower():
                    if 'ign.com' in href or href.startswith('/'):
                        game_links.append(link)
        
        if not game_links:
            log(f"  Keine Suchergebnisse gefunden")
            return None
        
        # Sammle alle Ergebnisse mit ihren Namen und berechne Match-Scores
        results = []
        for link in game_links:
            # Extrahiere den Spielnamen aus dem Link-Text oder umliegenden Elementen
            link_text = link.get_text(strip=True)
            
            # Versuche den Namen aus dem Link oder umliegenden Elementen zu extrahieren
            parent = link.parent
            game_title = link_text
            
            # Suche nach Titel-Elementen in der Nähe
            if parent:
                title_elem = parent.find(['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'strong', 'b', 'span'])
                if title_elem:
                    game_title = title_elem.get_text(strip=True)
                else:
                    # Versuche den Text des Parent-Elements
                    parent_text = parent.get_text(strip=True)
                    if parent_text and len(parent_text) > len(link_text):
                        game_title = parent_text.split('\n')[0].strip()
            
            href = link.get('href')
            if not href.startswith('http'):
                href = urljoin(BASE_URL, href)
            
            # Berechne Match-Score
            score = calculate_match_score(game_name, game_title)
            
            results.append({
                'url': href,
                'title': game_title,
                'score': score
            })
        
        # Sortiere nach Score (höchster zuerst)
        results.sort(key=lambda x: x['score'], reverse=True)
        
        if results:
            best_match = results[0]
            # Validiere, ob der Score hoch genug ist (Mindest-Score: 40)
            if best_match['score'] >= 40:
                log(f"  Bestes Match: '{best_match['title']}' (Score: {best_match['score']})")
                if len(results) > 1:
                    log(f"  Weitere Ergebnisse: {len(results) - 1}")
                
                # Zusätzliche Validierung: Lade die Seite und prüfe den tatsächlichen Titel
                try:
                    driver.get(best_match['url'])
                    time.sleep(2)
                    page_source_validation = driver.page_source
                    soup_validation = BeautifulSoup(page_source_validation, 'html.parser')
                    
                    # Suche nach dem Haupttitel auf der Seite
                    h1_title = soup_validation.find('h1')
                    actual_title = h1_title.get_text(strip=True) if h1_title else driver.title
                    
                    # Berechne Match-Score für den tatsächlichen Titel
                    actual_score = calculate_match_score(game_name, actual_title)
                    
                    if actual_score >= 40:
                        log(f"  Titel validiert: '{actual_title}' (Score: {actual_score})")
                        return best_match['url']
                    else:
                        log(f"  Warnung: Titel auf der Seite stimmt nicht überein: '{actual_title}' (Score: {actual_score})")
                        log(f"  Verwende trotzdem das beste Match (Score: {best_match['score']})")
                        return best_match['url']
                except Exception as e:
                    log(f"  Warnung: Konnte Titel nicht validieren: {e}")
                    log(f"  Verwende trotzdem das beste Match (Score: {best_match['score']})")
                    return best_match['url']
            else:
                log(f"  Kein ausreichend gutes Match gefunden. Bestes Ergebnis: '{best_match['title']}' (Score: {best_match['score']})")
                log(f"  Mindest-Score von 40 nicht erreicht. Überspringe dieses Ergebnis.")
                return None
        
        return None
    except Exception as e:
        log(f"Fehler bei der Suche nach '{game_name}': {e}")
        import traceback
        log(f"  Traceback: {traceback.format_exc()}")
        return None


def get_game_details(driver, game_url):
    """Ruft die Detailseite eines Spiels auf und extrahiert Informationen"""
    try:
        driver.get(game_url)
        time.sleep(3)  # Warte auf Seitenladung und JavaScript-Ausführung
        
        # Hole den Seitenquelltext nach JavaScript-Ausführung
        page_source = driver.page_source
        soup = BeautifulSoup(page_source, 'html.parser')
        
        details = {
            'image_url': None,
            'release_date': None,
            'platform': None,
            'developer': None
        }
        
        # Suche nach Bild (IGN verwendet verschiedene Selektoren)
        # Suche nach og:image oder ähnlichen Meta-Tags
        og_image = soup.find('meta', property='og:image')
        if og_image:
            img_url = og_image.get('content')
            if img_url:
                if img_url.startswith('//'):
                    img_url = 'https:' + img_url
                elif not img_url.startswith('http'):
                    img_url = urljoin(BASE_URL, img_url)
                details['image_url'] = img_url
        
        # Alternative: Suche nach Bildern in der Seite
        if not details['image_url']:
            images = soup.find_all('img')
            for img in images:
                img_src = img.get('src') or img.get('data-src')
                if img_src and ('cover' in img_src.lower() or 'box' in img_src.lower() or 'art' in img_src.lower()):
                    if img_src.startswith('//'):
                        img_src = 'https:' + img_src
                    elif not img_src.startswith('http'):
                        img_src = urljoin(BASE_URL, img_src)
                    details['image_url'] = img_src
                    break
        
        # Suche nach Release Date in data-cy="release-date"
        release_date_elem = soup.find(attrs={'data-cy': 'release-date'})
        if release_date_elem:
            release_text = release_date_elem.get_text(strip=True)
            # Extrahiere nur das Jahr (4-stellig)
            year_match = re.search(r'\b(19|20)\d{2}\b', release_text)
            if year_match:
                details['release_date'] = year_match.group()
            else:
                details['release_date'] = release_text
        
        # Finde zuerst das object-summary-box Element und suche nur darin für Platform, Developer und Genre
        object_summary_box = soup.find(attrs={'data-cy': 'object-summary-box'})
        
        if object_summary_box:
            # Suche nur innerhalb des object-summary-box Elements
            
            # Suche nach Platform in data-cy="platforms-container"
            platforms_container = object_summary_box.find(attrs={'data-cy': 'platforms-container'})
            if platforms_container:
                # Finde alle Elemente mit title-Attribut im Container
                platform_elements = platforms_container.find_all(attrs={'title': True})
                if platform_elements:
                    # Nimm den title des letzten Elements
                    last_elem = platform_elements[-1]
                    platform_title = last_elem.get('title')
                    if platform_title:
                        details['platform'] = platform_title
                else:
                    # Fallback: Nimm den Text des letzten Elements
                    all_elements = platforms_container.find_all(True)
                    if all_elements:
                        last_elem = all_elements[-1]
                        platform_text = last_elem.get_text(strip=True)
                        if platform_text:
                            details['platform'] = platform_text
            
            # Suche nach Developer in data-cy="producerLink"
            producer_links = object_summary_box.find_all(attrs={'data-cy': 'producerLink'})
            if producer_links:
                developers = []
                for link in producer_links:
                    developer_text = link.get_text(strip=True)
                    if developer_text:
                        developers.append(developer_text)
                if developers:
                    # Verbinde alle Developer mit " I " als Trennzeichen
                    details['developer'] = ' I '.join(developers)
            
            # Suche nach Genre in data-cy="genreLink"
            genre_links = object_summary_box.find_all(attrs={'data-cy': 'genreLink'})
            if genre_links:
                genres = []
                for link in genre_links:
                    genre_text = link.get_text(strip=True)
                    if genre_text:
                        genres.append(genre_text)
                if genres:
                    # Verbinde alle Genres mit "|" als Trennzeichen
                    details['genre'] = '|'.join(genres)
        
        # Alternative: Suche in strukturierten Daten
        if not details['release_date'] or not details['platform'] or not details['developer']:
            # Suche nach JSON-LD strukturierten Daten
            json_scripts = soup.find_all('script', type='application/ld+json')
            for script in json_scripts:
                try:
                    data = json.loads(script.string)
                    if isinstance(data, dict):
                        # Release Date
                        if not details['release_date'] and 'datePublished' in data:
                            date_str = str(data['datePublished'])
                            year_match = re.search(r'(\d{4})', date_str)
                            if year_match:
                                details['release_date'] = year_match.group(1)
                        
                        # Platform
                        if not details['platform'] and 'gamePlatform' in data:
                            details['platform'] = str(data['gamePlatform'])
                        
                        # Developer
                        if not details['developer'] and 'author' in data:
                            author = data['author']
                            if isinstance(author, dict) and 'name' in author:
                                details['developer'] = author['name']
                            elif isinstance(author, str):
                                details['developer'] = author
                except:
                    pass
        
        return details
    except Exception as e:
        log(f"Fehler beim Abrufen der Spiel-Details: {e}")
        return None


def download_image(image_url, game_name, save_dir):
    """Lädt ein Bild herunter und speichert es"""
    try:
        response = requests.get(image_url, timeout=10, headers={
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })
        response.raise_for_status()
        
        # Bestimme Dateierweiterung
        ext = os.path.splitext(image_url)[1] or '.jpg'
        if '?' in ext:
            ext = ext.split('?')[0]
        
        # Erstelle sicheren Dateinamen
        safe_name = re.sub(r'[^\w\s-]', '', game_name).strip()
        safe_name = re.sub(r'[-\s]+', '-', safe_name)
        filename = f"{safe_name}{ext}"
        filepath = os.path.join(save_dir, filename)
        
        # Speichere das Bild
        with open(filepath, 'wb') as f:
            f.write(response.content)
        
        return filename
    except Exception as e:
        log(f"Fehler beim Herunterladen des Bildes: {e}")
        return None


def main():
    # Initialisiere WebDriver
    driver = init_driver()
    if not driver:
        log("Konnte WebDriver nicht initialisieren. Beende Programm.")
        return
    
    try:
        # Lese Excel-Datei
        try:
            df = pd.read_excel(EXCEL_FILE)
            log(f"Excel-Datei geladen: {len(df)} Einträge gefunden")
            log(f"Spalten: {list(df.columns)}")
        except Exception as e:
            log(f"Fehler beim Lesen der Excel-Datei: {e}")
            return
        
        # Liste zum Sammeln der Ergebnisse
        results = []
        
        # Verarbeite jeden Eintrag
        for index, row in tqdm(df.iterrows(), total=len(df), desc="Scraping", unit="Spiel"):
            success = False
            # Extrahiere Werte
            platz = row['Platz']
            spielename = row['Spielename']
            bild = row['Bild']
            
            # Prüfe ob Bild vorhanden ist
            if pd.isna(bild) or str(bild).strip() == '':
                # Suche nach dem Spiel
                log(f"\nSuche nach: {spielename}")
                game_url = search_game(driver, str(spielename))
                
                if game_url:
                    success = True
                    log(f"  Gefunden: {game_url}")
                    time.sleep(1)  # Höfliche Pause zwischen Requests
                    
                    # Hole Spiel-Details
                    details = get_game_details(driver, game_url)
                    
                    if details and details.get('image_url'):
                        # Lade Bild herunter
                        log(f"  Lade Bild herunter: {details['image_url']}")
                        downloaded_file = download_image(
                            details['image_url'], 
                            str(spielename), 
                            IMG_DIR
                        )
                        
                        if downloaded_file:
                            bild = os.path.join(IMG_DIR, downloaded_file)
                            log(f"  Bild gespeichert: {bild}")
                        else:
                            bild = ''
                        
                        # Extrahiere Release Date (nur Jahr)
                        release_date = details.get('release_date', '') if details else ''
                        if release_date:
                            # Stelle sicher, dass nur das Jahr extrahiert wird
                            year_match = re.search(r'\b(19|20)\d{2}\b', str(release_date))
                            if year_match:
                                release_date = year_match.group()
                        
                        # Extrahiere Platform
                        platform = details.get('platform', '') if details else ''
                        
                        # Extrahiere Developer
                        developer = details.get('developer', '') if details else ''
                    else:
                        release_date = ''
                        platform = ''
                        developer = ''
                        bild = ''
                        log(f"  Keine Details gefunden")
                else:
                    release_date = ''
                    platform = ''
                    developer = ''
                    bild = ''
                    log(f"  Spiel nicht gefunden")
            else:
                # Bild ist bereits vorhanden, versuche trotzdem Release Date, Platform und Developer zu finden
                release_date = ''
                platform = ''
                developer = ''
                log(f"\nBild bereits vorhanden für: {spielename}")
                # Suche trotzdem nach Release Date, Platform und Developer
                game_url = search_game(driver, str(spielename))
                if game_url:
                    success = True
                    time.sleep(1)
                    details = get_game_details(driver, game_url)
                    if details:
                        release_date = details.get('release_date', '')
                        if release_date:
                            year_match = re.search(r'\b(19|20)\d{2}\b', str(release_date))
                            if year_match:
                                release_date = year_match.group()
                        platform = details.get('platform', '')
                        developer = details.get('developer', '')
            
            # Speichere Ergebnis in Liste
            results.append({
                'Platz': platz,
                'Spielename': spielename,
                'Bild': bild,
                'Release Date': release_date,
                'Plattform': platform,
                'Developer': developer
            })
            
            # Ausgabe
            log(f"\n{'='*60}")
            log(f"Platz: {platz}")
            log(f"Spielename: {spielename}")
            log(f"Bild: {bild}")
            log(f"Release Date: {release_date}")
            log(f"Plattform: {platform}")
            log(f"Developer: {developer}")
            log(f"{'='*60}")
            
            if success:
                time.sleep(3)
        
        # Speichere Ergebnisse in Excel-Datei
        try:
            results_df = pd.DataFrame(results)
            results_df.to_excel(OUTPUT_EXCEL_FILE, index=False)
            log(f"\n{'='*60}")
            log(f"Ergebnisse wurden in '{OUTPUT_EXCEL_FILE}' gespeichert.")
            log(f"{'='*60}")
        except Exception as e:
            log(f"\nFehler beim Speichern der Excel-Datei: {e}")
    finally:
        # Schließe den WebDriver
        driver.quit()


if __name__ == "__main__":
    main()
