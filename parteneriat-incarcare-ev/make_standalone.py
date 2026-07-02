import os
import base64
import sys

print("=== START STANDALONE HTML COMPILER ===")

# Normalization-safe paths for the desktop folder
paths_to_try = [
    os.path.expanduser("~/Desktop/Prezentări proiecte speciale - copie"),
    os.path.expanduser("~/Desktop/Prezentări proiecte speciale - copie"),
    os.path.expanduser("~/Downloads"),
    os.getcwd()
]

base_dir = None
for p in paths_to_try:
    if os.path.exists(p) and (os.path.exists(os.path.join(p, "images")) or os.path.exists(os.path.join(p, "parteneriat_incarcare_ev.html"))):
        base_dir = p
        break

if not base_dir:
    print("Eroare: Nu s-a putut găsi dosarul de lucru pe Desktop.")
    print("Vă rugăm să mutați acest script în dosarul 'Prezentări proiecte speciale - copie' și să îl rulați din nou.")
    sys.exit(1)

html_path = os.path.join(base_dir, "parteneriat_incarcare_ev.html")
if not os.path.exists(html_path):
    print(f"Eroare: Nu s-a găsit fișierul HTML la {html_path}")
    sys.exit(1)

print(f"Director detectat: {base_dir}")
print(f"Fișier HTML găsit: {html_path}")

# Read the HTML content
with open(html_path, "r", encoding="utf-8") as f:
    html_content = f.read()

images = {
    "ev_cover_hero.png": "images/ev_cover_hero.png",
    "cadillac_fool_arena.jpg": "images/cadillac_fool_arena.jpg",
    "ev_charger_close.png": "images/ev_charger_close.png",
    "cadillac_info_point.jpg": "images/cadillac_info_point.jpg",
    "ev_home_charging.png": "images/ev_home_charging.png",
    "logo_hlm_white.png": "images/logo_hlm_white.png"
}

image_data_js = "const IMAGE_DATA = {\n"

for name, rel_path in images.items():
    img_path = os.path.join(base_dir, rel_path)
    if os.path.exists(img_path):
        print(f"Se codifică în Base64: {rel_path}")
        with open(img_path, "rb") as img_f:
            encoded = base64.b64encode(img_f.read()).decode("utf-8")
        ext = "png" if name.endswith(".png") else "jpeg"
        data_url = f"data:image/{ext};base64,{encoded}"
        image_data_js += f"    \"{name}\": \"{data_url}\",\n"
        
        # Replace relative links inside HTML src and CSS url attributes
        html_content = html_content.replace(f"'{rel_path}'", f"'{data_url}'")
        html_content = html_content.replace(f'"{rel_path}"', f'"{data_url}"')
    else:
        print(f"Atenție: Imaginea {rel_path} nu a fost găsită la {img_path}!")
        image_data_js += f"    \"{name}\": \"\",\n"

image_data_js += "};\n"

# Inline the Base64 lookup dictionary inside the script tag
if "// CLIENT-SIDE POWERPOINT EXPORT (PptxGenJS)" in html_content:
    html_content = html_content.replace(
        "// CLIENT-SIDE POWERPOINT EXPORT (PptxGenJS)",
        f"// CLIENT-SIDE POWERPOINT EXPORT (PptxGenJS)\n        {image_data_js}"
    )
elif "function exportToPPTX()" in html_content:
    html_content = html_content.replace(
        "function exportToPPTX()",
        f"{image_data_js}\n        function exportToPPTX()"
    )

# Save the final standalone file on Desktop
out_path = os.path.join(base_dir, "parteneriat_incarcare_ev_standalone.html")
try:
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"\nSucces! Fișierul standalone a fost salvat la:\n{out_path}")
    print("Acum puteți deschide acest fișier direct în Chrome sau Safari și să descărcați PowerPoint-ul fără erori CORS.")
except Exception as e:
    print(f"Eroare la scrierea fișierului: {e}")
