import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import os
import requests
from io import BytesIO
from urllib.parse import urlparse
from tqdm import tqdm
import re

# Konfiguration
EXCEL_FILE = "output.xlsx"
OUTPUT_DIR = "output_images"
IMAGE_SIZE = (1000, 1000)

# Erstelle Output-Ordner falls nicht vorhanden
os.makedirs(OUTPUT_DIR, exist_ok=True)


def find_font(font_name, size):
    """Sucht nach einer Schriftart und gibt ein Font-Objekt zurück"""
    # Mögliche Pfade und Varianten
    possible_paths = [
        f"C:/Windows/Fonts/{font_name}.ttf",
        f"C:/Windows/Fonts/{font_name.lower()}.ttf",
        f"C:/Windows/Fonts/{font_name.upper()}.ttf",
        f"C:/Windows/Fonts/{font_name.capitalize()}.ttf",
        f"{font_name}.ttf",
        f"{font_name.lower()}.ttf",
        f"{font_name.upper()}.ttf",
        f"{font_name.capitalize()}.ttf",
    ]
    
    # Auch nach .otf suchen
    otf_paths = [
        f"C:/Windows/Fonts/{font_name}.otf",
        f"C:/Windows/Fonts/{font_name.lower()}.otf",
        f"C:/Windows/Fonts/{font_name.upper()}.otf",
        f"C:/Windows/Fonts/{font_name.capitalize()}.otf",
        f"{font_name}.otf",
        f"{font_name.lower()}.otf",
        f"{font_name.upper()}.otf",
        f"{font_name.capitalize()}.otf",
    ]
    
    all_paths = possible_paths + otf_paths
    
    # Versuche jeden Pfad
    for path in all_paths:
        try:
            if os.path.exists(path):
                return ImageFont.truetype(path, size)
        except:
            continue
    
    # Wenn nicht gefunden, suche im Fonts-Ordner nach ähnlichen Namen
    try:
        fonts_dir = "C:/Windows/Fonts"
        if os.path.exists(fonts_dir):
            for file in os.listdir(fonts_dir):
                if font_name.lower() in file.lower() and (file.endswith('.ttf') or file.endswith('.otf')):
                    font_path = os.path.join(fonts_dir, file)
                    try:
                        return ImageFont.truetype(font_path, size)
                    except:
                        continue
    except:
        pass
    
    # Fallback auf Standard-Schriftart
    return ImageFont.load_default()


def format_release_date(value):
    """Formatiert das Release Date ohne Dezimalstellen oder Null-Werte."""
    if pd.isna(value):
        return ""
    if isinstance(value, (int,)):
        return str(int(value))
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).rstrip('0').rstrip('.')
    value_str = str(value).strip()
    # Entferne trailing '.0' oder ',0'
    value_str = re.sub(r'[.,]0$', '', value_str)
    return value_str


def remove_special_characters(value):
    """Entfernt Sonderzeichen und reduziert Mehrfach-Leerzeichen."""
    if not value:
        return ""
    cleaned = re.sub(r'[^A-Za-z0-9 ]+', ' ', value)
    cleaned = re.sub(r'\s+', ' ', cleaned)
    return cleaned.strip()


def load_image_from_url_or_path(image_path):
    """Lädt ein Bild von einer URL oder einem lokalen Pfad"""
    try:
        # Prüfe ob es eine URL ist
        if image_path.startswith('http://') or image_path.startswith('https://'):
            response = requests.get(image_path, timeout=10)
            response.raise_for_status()
            img = Image.open(BytesIO(response.content))
        else:
            # Lokaler Pfad
            if os.path.exists(image_path):
                img = Image.open(image_path)
            else:
                return None
        
        # Konvertiere zu RGB falls nötig (für PNG mit Alpha-Kanal)
        if img.mode in ('RGBA', 'LA', 'P'):
            # Erstelle weißes Hintergrundbild
            rgb_img = Image.new('RGB', img.size, (255, 255, 255))
            if img.mode == 'P':
                img = img.convert('RGBA')
            rgb_img.paste(img, mask=img.split()[-1] if img.mode in ('RGBA', 'LA') else None)
            img = rgb_img
        elif img.mode != 'RGB':
            img = img.convert('RGB')
        
        return img
    except Exception as e:
        print(f"Fehler beim Laden des Bildes '{image_path}': {e}")
        return None


def create_game_image(platz, spielename, bild_path, release_date, plattform, developer, output_path):
    """Erstellt ein 1000x1000px Bild mit allen gewünschten Elementen"""
    # Erstelle weißes Hintergrundbild (RGBA für Transparenz)
    img = Image.new('RGBA', IMAGE_SIZE, (255, 255, 255, 255))
    draw = ImageDraw.Draw(img)
    
    # Lade das Spielbild
    game_image = None
    if pd.notna(bild_path) and str(bild_path).strip():
        game_image = load_image_from_url_or_path(str(bild_path))
    
    # Füge das Spielbild hinzu (zentriert, ggf. skalieren/zuschneiden)
    if game_image:
        game_width, game_height = game_image.size
        
        # Stelle sicher, dass das Spielbild RGB ist (für RGBA-Hintergrund)
        if game_image.mode != 'RGB':
            game_image = game_image.convert('RGB')
            game_width, game_height = game_image.size
        
        if game_width > IMAGE_SIZE[0] or game_height > IMAGE_SIZE[1]:
            # Skaliere so, dass die kleinere Seite 1000px wird (Cover-Effekt)
            ratio = IMAGE_SIZE[0] / min(game_width, game_height)
            new_width = max(int(round(game_width * ratio)), IMAGE_SIZE[0])
            new_height = max(int(round(game_height * ratio)), IMAGE_SIZE[1])
            game_image = game_image.resize((new_width, new_height), Image.Resampling.LANCZOS)
            game_width, game_height = game_image.size
            
            # Zuschneiden auf 1000x1000 (zentriert)
            left = max((game_width - IMAGE_SIZE[0]) // 2, 0)
            top = max((game_height - IMAGE_SIZE[1]) // 2, 0)
            right = left + IMAGE_SIZE[0]
            bottom = top + IMAGE_SIZE[1]
            game_image = game_image.crop((left, top, right, bottom))
            game_width, game_height = game_image.size

        else:
            # Falls Bild kleiner ist, zentriert platzieren (kein Skalieren)
            pass
        
        # Zentriere das Bild
        x_offset = (IMAGE_SIZE[0] - game_width) // 2
        y_offset = (IMAGE_SIZE[1] - game_height) // 2
        # Konvertiere zu RGBA für das Einfügen
        game_image_rgba = Image.new('RGBA', IMAGE_SIZE, (255, 255, 255, 0))
        game_image_rgba.paste(game_image, (x_offset, y_offset))
        img = Image.alpha_composite(img, game_image_rgba)
        # Erstelle Draw-Objekt neu nach dem Einfügen
        draw = ImageDraw.Draw(img)
    
    # Lade Foxxy-Schriftart
    font_large = find_font("Foxxy", 48)
    font_medium = find_font("Foxxy", 36)
    font_small = find_font("Foxxy", 28)
    font_developer = find_font("Foxxy", 24)  # Kleinere Schriftart für Developer
    
    # Berechne zuerst die Höhe der ReleaseDate/Platform/Developer Box
    release_text = format_release_date(release_date)
    platform_text = str(plattform).strip() if pd.notna(plattform) else ""
    developer_text_raw = str(developer).strip() if pd.notna(developer) else ""
    developer_text = remove_special_characters(developer_text_raw) if developer_text_raw else ""
    
    date_platform_parts = [part for part in [release_text, platform_text] if part]
    date_platform_text = " I ".join(date_platform_parts) if date_platform_parts else ""
    
    # Berechne Höhe der ersten Zeile (ReleaseDate/Platform)
    line1_height = 0
    if date_platform_text:
        bbox1 = draw.textbbox((0, 0), date_platform_text, font=font_medium)
        line1_height = bbox1[3] - bbox1[1]
    
    # Berechne Höhe der zweiten Zeile (Developer)
    line2_height = 0
    if developer_text:
        bbox2 = draw.textbbox((0, 0), developer_text, font=font_developer)
        line2_height = bbox2[3] - bbox2[1]
    
    padding = 10
    line_spacing = 5  # Abstand zwischen den Zeilen
    info_box_height = 0
    if line1_height > 0 or line2_height > 0:
        info_box_height = padding * 2
        if line1_height > 0:
            info_box_height += line1_height
        if line2_height > 0:
            info_box_height += line2_height
            if line1_height > 0:
                info_box_height += line_spacing
    
    # Rang-Box soll 25% höher sein als die Info-Box
    badge_width = 125
    badge_height = int(info_box_height * 1.25) if info_box_height > 0 else 60
    badge_top = 20
    
    # Füge Rang oben links hinzu
    rang_text = f"{platz}"
    bbox = draw.textbbox((0, 0), rang_text, font=font_large)
    text_width = bbox[2] - bbox[0]
    text_height = bbox[3] - bbox[1]
    draw.rectangle(
        [(0, badge_top), (badge_width, badge_top + badge_height)],
        fill=(0, 0, 0, 180),
        outline=None
    )
    text_x = int(max(badge_width - padding - text_width, padding))
    text_y = int(badge_top + (badge_height - text_height) / 2)
    draw.text((text_x, text_y), rang_text, fill=(255, 255, 255, 255), font=font_large)
    
    # Füge Release Date, Plattform und Developer oben rechts hinzu
    if date_platform_text or developer_text:
        # Berechne die maximale Textbreite für die Box
        max_text_width = 0
        if date_platform_text:
            bbox1 = draw.textbbox((0, 0), date_platform_text, font=font_medium)
            max_text_width = max(max_text_width, bbox1[2] - bbox1[0])
        if developer_text:
            bbox2 = draw.textbbox((0, 0), developer_text, font=font_developer)
            max_text_width = max(max_text_width, bbox2[2] - bbox2[0])
        
        # Box-Breite: maximale Textbreite + Padding auf beiden Seiten
        box_width = max_text_width + 2 * padding
        # Box rechtsbündig positionieren
        box_left = IMAGE_SIZE[0] - box_width
        box_top = badge_top
        box_height = info_box_height
        
        # Zeichne Hintergrund für bessere Lesbarkeit (halbtransparent) - rechtsbündig
        draw.rectangle(
            [(box_left, box_top), (IMAGE_SIZE[0], box_top + box_height)],
            fill=(0, 0, 0, 180),
            outline=None
        )
        
        # Zeichne erste Zeile (ReleaseDate/Platform) - rechtsbündig
        current_y = box_top + padding
        if date_platform_text:
            bbox1 = draw.textbbox((0, 0), date_platform_text, font=font_medium)
            line1_height = bbox1[3] - bbox1[1]
            line1_text_width = bbox1[2] - bbox1[0]
            line1_x_pos = IMAGE_SIZE[0] - padding - line1_text_width
            draw.text((line1_x_pos, current_y), date_platform_text, fill=(255, 255, 255, 255), font=font_medium)
            current_y += line1_height + line_spacing
        
        # Zeichne zweite Zeile (Developer) - rechtsbündig
        if developer_text:
            bbox_dev = draw.textbbox((0, 0), developer_text, font=font_developer)
            dev_text_width = bbox_dev[2] - bbox_dev[0]
            dev_x_pos = IMAGE_SIZE[0] - padding - dev_text_width
            draw.text((dev_x_pos, current_y), developer_text, fill=(255, 255, 255, 255), font=font_developer)
    
    # Füge Spielenamen unten zentriert hinzu
    spielename_text_raw = str(spielename) if pd.notna(spielename) else ""
    spielename_text = remove_special_characters(spielename_text_raw)
    if spielename_text:
        bottom_margin = 30
        title_box_height = 100
        max_text_width = IMAGE_SIZE[0] - 2 * padding
        font_size = 48
        min_font_size = 20
        title_font = find_font("Foxxy", font_size)
        bbox = draw.textbbox((0, 0), spielename_text, font=title_font)
        text_width = bbox[2] - bbox[0]
        text_height = bbox[3] - bbox[1]

        while text_width > max_text_width and font_size > min_font_size:
            font_size -= 2
            title_font = find_font("Foxxy", font_size)
            bbox = draw.textbbox((0, 0), spielename_text, font=title_font)
            text_width = bbox[2] - bbox[0]
            text_height = bbox[3] - bbox[1]

        box_bottom = IMAGE_SIZE[1] - bottom_margin
        box_top = box_bottom - title_box_height
        draw.rectangle(
            [(0, box_top), (IMAGE_SIZE[0], box_bottom)],
            fill=(0, 0, 0, 180),
            outline=None
        )

        x_pos = int((IMAGE_SIZE[0] - text_width) / 2)
        text_y = int(box_top + (title_box_height - text_height) / 2)
        draw.text((x_pos, text_y), spielename_text, fill=(255, 255, 255, 255), font=title_font)
    
    # Konvertiere zurück zu RGB für die Ausgabe (PNG unterstützt RGBA, aber für Kompatibilität)
    img_rgb = Image.new('RGB', IMAGE_SIZE, (255, 255, 255))
    img_rgb.paste(img, mask=img.split()[3] if img.mode == 'RGBA' else None)
    
    # Speichere das Bild
    img_rgb.save(output_path, 'PNG', quality=95)
    return output_path


def main():
    # Lese Excel-Datei
    try:
        df = pd.read_excel(EXCEL_FILE)
        print(f"Excel-Datei geladen: {len(df)} Einträge gefunden")
        print(f"Spalten: {list(df.columns)}")
    except Exception as e:
        print(f"Fehler beim Lesen der Excel-Datei: {e}")
        return
    
    # Verarbeite jeden Eintrag
    for index, row in tqdm(df.iterrows(), total=len(df), desc="Erstelle Bilder", unit="Bild"):
        platz = row['Platz']
        spielename = row['Spielename']
        bild = row['Bild']
        release_date = row['Release Date']
        plattform = row['Plattform']
        developer = row.get('Developer', '')  # Developer-Spalte lesen, falls vorhanden
        
        # Erstelle sicheren Dateinamen
        safe_name = str(spielename).replace('/', '-').replace('\\', '-').replace(':', '-')
        safe_name = ''.join(c for c in safe_name if c.isalnum() or c in (' ', '-', '_')).strip()
        safe_name = safe_name.replace(' ', '-')
        output_filename = f"{platz:03d}-{safe_name}.png"
        output_path = os.path.join(OUTPUT_DIR, output_filename)
        
        # Erstelle das Bild
        create_game_image(platz, spielename, bild, release_date, plattform, developer, output_path)
    
    print(f"\n{'='*60}")
    print(f"Alle Bilder wurden in '{OUTPUT_DIR}' gespeichert.")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()

