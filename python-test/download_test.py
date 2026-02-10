import requests
import os

# Zielordner
save_folder = "nhm_pdf_test"
os.makedirs(save_folder, exist_ok=True)

# Beispiel‑PDF‑URL
pdf_url = "http://verlag.nhm-wien.ac.at/pdfs/125B_045081_van_den_Elzen.pdf"
filename = os.path.join(save_folder, pdf_url.split("/")[-1])

print(f"Lade herunter: {filename}")

r = requests.get(pdf_url)
if r.status_code == 200:
    with open(filename, "wb") as f:
        f.write(r.content)
    print("Download erfolgreich:", filename)
else:
    print("Fehler beim Download:", r.status_code)
