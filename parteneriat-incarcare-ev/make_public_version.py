import os
import re
import subprocess

print("=== CREATING PUBLIC NON-EDITABLE VERSION ===")

paths = [
    "/Users/calin/Desktop/Prezentări proiecte speciale - copie",
    "/Users/calin/Desktop/Prezentări proiecte speciale - copie"
]
base_dir = None
for p in paths:
    if os.path.exists(p):
        base_dir = p
        break

if not base_dir:
    print("Eroare: Nu s-a găsit directorul pe Desktop.")
    exit(1)

html_path = os.path.join(base_dir, "parteneriat_incarcare_ev.html")
if not os.path.exists(html_path):
    print("Eroare: Nu s-a găsit fișierul HTML.")
    exit(1)

with open(html_path, 'r', encoding='utf-8') as f:
    html_content = f.read()

# 1. Disable contenteditable
print("Disabling editing (contenteditable='false')...")
html_content = html_content.replace('contenteditable="true"', 'contenteditable="false"')

# 2. Hide edit toolbar and download buttons in CSS
print("Hiding edit toolbar and download buttons...")
hide_styles = """
        /* Hide edit and download UI on public view-only page */
        .edit-toolbar, .storage-warning-banner, .download-btn {
            display: none !important;
        }
"""
if "</style>" in html_content:
    html_content = html_content.replace("</style>", f"{hide_styles}\n    </style>")

# Save to public html file
public_html_path = os.path.join(base_dir, "parteneriat_incarcare_ev_public.html")
with open(public_html_path, 'w', encoding='utf-8') as f:
    f.write(html_content)
print(f"Public version saved to: {public_html_path}")

# Upload to tiiny.host via curl
print("Uploading public version to tiiny.host...")
try:
    result = subprocess.run([
        "curl", "-sS", "-X", "POST", "https://ext.tiiny.host/v1/upload",
        "-H", "x-email: calin@headliners.ro",
        "-F", f"files=@{public_html_path}"
    ], capture_output=True, text=True, check=True)
    
    print("Upload response:")
    print(result.stdout)
except Exception as e:
    print("Upload failed:", e)
