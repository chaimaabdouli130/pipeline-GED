import pytesseract
pytesseract.pytesseract.tesseract_cmd = r"C:\\Tesseract\\tesseract.exe"

import tkinter as tk
from tkinter import filedialog, messagebox
import comtypes.client
from PIL import Image
import os
import cv2
import numpy as np
import datetime
from pdf2image import convert_from_path
import xml.etree.ElementTree as ET
from xml.dom import minidom
import unicodedata
import shutil
import re
import json

dernier_image_traitee = None
dernier_texte_ocr = None
dernier_fichier_xml = None
invoice_data = {}

def nettoyer_nom_fichier(chemin_original):
    dossier, nom_fichier = os.path.split(chemin_original)
    nom_sans_accent = unicodedata.normalize('NFKD', nom_fichier).encode('ASCII', 'ignore').decode('utf-8')
    nom_nettoye = nom_sans_accent.replace(' ', '_').replace("'", "")
    nouveau_chemin = os.path.join(dossier, nom_nettoye)
    if nouveau_chemin != chemin_original:
        shutil.copy(chemin_original, nouveau_chemin)
    return nouveau_chemin

def traiter_image(path_image):
    path_image = nettoyer_nom_fichier(path_image)
    img = cv2.imread(path_image)
    if img is None:
        raise ValueError(f"Impossible d'ouvrir l'image : {path_image}")
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    denoised = cv2.fastNlMeansDenoising(gray, h=30)
    _, binary = cv2.threshold(denoised, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    contours, _ = cv2.findContours(binary, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    gray = cv2.bilateralFilter(gray, 11, 17, 17)
    _, binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    if contours:
        cnt = max(contours, key=cv2.contourArea)
        x, y, w, h = cv2.boundingRect(cnt)
        cropped = binary[y:y+h, x:x+w]
    else:
        cropped = binary
    nouveau_path = path_image.replace(".png", "_pretraite.png")
    cv2.imwrite(nouveau_path, cropped)
    return nouveau_path

def choisir_dossier():
    dossier = filedialog.askdirectory(title="Choisir le dossier d'enregistrements")
    dossier_var.set(dossier)

def lancer_numerisation():
    global dernier_image_traitee
    dossier = dossier_var.get()
    if not dossier:
        messagebox.showerror("Erreur", "Veuillez sélectionner un dossier.")
        return
    try:
        wia = comtypes.client.CreateObject("WIA.CommonDialog")
        image = wia.ShowAcquireImage(FormatID="{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}")
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        nom_fichier_image = f"scan_{timestamp}.png"
        chemin_image = os.path.join(dossier, nom_fichier_image)
        image.SaveFile(chemin_image)
        chemin_image_traitee = traiter_image(chemin_image)
        dernier_image_traitee = chemin_image_traitee
        messagebox.showinfo("Succès", f"Scan terminé : {nom_fichier_image}")
    except Exception as e:
        messagebox.showerror("Erreur", f"Erreur de numérisation :\n{str(e)}")

def importer_image():
    global dernier_image_traitee
    chemin = filedialog.askopenfilename(
        title="Importer un document déjà numérisé",
        filetypes=[("Fichiers image ou PDF", "*.png *.jpg *.jpeg *.tif *.tiff *.pdf")]
    )
    if not chemin:
        return
    if chemin.lower().endswith(('.png', '.jpg', '.jpeg', '.tif', '.tiff')):
        chemin_traite = traiter_image(chemin)
        dernier_image_traitee = chemin_traite
        messagebox.showinfo("Import réussi", f"Image traitée :\n{chemin_traite}")
    elif chemin.lower().endswith('.pdf'):
        try:
            pages = convert_from_path(chemin, dpi=300)
            if not pages:
                messagebox.showerror("Erreur", "Aucune page trouvée.")
                return
            dernier_chemin = ""
            for i, page in enumerate(pages):
                img_path = os.path.join(
                    os.path.dirname(chemin),
                    f"{os.path.splitext(os.path.basename(chemin))[0]}_page{i+1}.png"
                )
                page.save(img_path, "PNG")
                chemin_traite = traiter_image(img_path)
                dernier_chemin = chemin_traite
            dernier_image_traitee = dernier_chemin
            messagebox.showinfo("Import PDF", "Prêt pour OCR.")
        except Exception as e:
            messagebox.showerror("Erreur PDF", f"Erreur PDF :\n{str(e)}")


def extraire_donnees_ocr(texte):
    lines = [l.strip() for l in texte.splitlines() if l.strip()]
    data = {
        "numero_facture": "Inconnu",
        "date_facture": "Inconnue",
        "total": "Inconnu",
        "tva": "Inconnue",
        "fournisseur": "Inconnu",
        "adresse_fournisseur": "Inconnu",
        "telephone_fournisseur": "Inconnu",
        "client": "Inconnu",
        "adresse_client": "Inconnu",
        "telephone_client": "Inconnu",
        "lignes_produits": []
    }

   
    for line in lines:
        m = re.search(r'(N(?:°|o)?\.?\s*facture|Facture\s*N(?:°|o)?\.?)\s*[:\-]?\s*([A-Za-z0-9\-\/]+)', line, re.I)
        if m:
            data["numero_facture"] = m.group(2).strip()
            break

  
    for line in lines:
        m = re.search(r'(\d{1,2}[\/\-\.\s]\d{1,2}[\/\-\.\s](?:20|19)\d{2})', line)
        if m:
            data["date_facture"] = m.group(1).strip()
            break

    for line in lines[::-1]:
        m = re.search(r'(Total\s*(TTC)?|Montant TTC|Total général|Total à payer)\s*[:\-]?\s*([\d\s.,]+)', line, re.I)
        if m:
            montant = m.group(3).replace(' ', '').replace(',', '.')
            data["total"] = montant
            break

    for line in lines:
        m = re.search(r'TVA\s*[:\-]?\s*(\d{1,2}%?)', line, re.I)
        if m:
            data["tva"] = m.group(1)
            break

    noms = []
    for line in lines:
      
        if re.search(r'[A-Z][a-z]+', line) and len(line) > 3:
            noms.append(line)
        if len(noms) >= 2:
            break

    if len(noms) >= 1:
        data["fournisseur"] = noms[0]
    if len(noms) >= 2:
        data["client"] = noms[1]

    def extraire_adresse_apres_nom(start_index):
        addr = []
        keywords_adresse = ['rue', 'cité', 'avenue', 'bd', 'boulevard', 'lot', 'ville', 'zone', 'quartier', 'impasse', 'residence', 'route']
        for i in range(start_index+1, min(start_index+6, len(lines))):
            if any(k in lines[i].lower() for k in keywords_adresse):
                addr.append(lines[i])
           
        return ', '.join(addr) if addr else "Inconnue"

    if noms:
        idx_fournisseur = lines.index(noms[0])
        data["adresse_fournisseur"] = extraire_adresse_apres_nom(idx_fournisseur)

    if len(noms) > 1:
        idx_client = lines.index(noms[1])
        data["adresse_client"] = extraire_adresse_apres_nom(idx_client)
    def extraire_telephone_autour(index):
        tel_regex = r'((?:\+?\d{1,3}[\s\-\.])?(?:\(?\d{2,4}\)?[\s\-\.])?\d{2,4}[\s\-\.]?\d{2,4}[\s\-\.]?\d{2,4})'
        for i in range(index+1, min(index+8, len(lines))):
            if re.search(tel_regex, lines[i]):
                return re.search(tel_regex, lines[i]).group(1)
        return "Inconnu"

    if noms:
        data["telephone_fournisseur"] = extraire_telephone_autour(idx_fournisseur)
    if len(noms) > 1:
        data["telephone_client"] = extraire_telephone_autour(idx_client)
    produits = []
    debut_produits = -1
    for i, line in enumerate(lines):
        if re.search(r'désignation|description|référence|produit', line, re.I):
            debut_produits = i + 1
            break

    if debut_produits >= 0:
        for line in lines[debut_produits:]:
            if re.search(r'quantit|prix|montant|total|taxe', line, re.I):
                continue
            parts = re.split(r'\s{2,}', line) 
            if len(parts) >= 2:
                designation = parts[0]
                quantite = "1"
                prix_unitaire = "Inconnu"
                total_ligne = "Inconnu"
                for part in parts[1:]:
                    if re.match(r'^\d+$', part):
                        quantite = part
                    elif re.match(r'^[\d.,]+$', part):
                        prix_unitaire = part.replace(',', '.')
                produits.append({
                    "designation": designation,
                    "quantite": quantite,
                    "prix_unitaire": prix_unitaire,
                    "total": total_ligne
                })

    data["lignes_produits"] = produits

    return data

def faire_ocr():
    global dernier_texte_ocr, invoice_data
    if not dernier_image_traitee:
        messagebox.showerror("Erreur", "Aucune image traitée.")
        return
    try:
        texte = pytesseract.image_to_string(
            Image.open(dernier_image_traitee),
            lang='fra+ara+eng+frk',
            config='--psm 4 -c preserve_interword_spaces=1'
        )
        texte = re.sub(r'[^\x20-\x7E\u0600-\u06FF\n\r\t]+', '', texte)
        texte = re.sub(r'[ \t]+', ' ', texte)
        dernier_texte_ocr = texte.strip()
        invoice_data = extraire_donnees_ocr(dernier_texte_ocr)
        messagebox.showinfo("Texte détecté", dernier_texte_ocr if dernier_texte_ocr else "Aucun texte détecté.")
    except Exception as e:
        messagebox.showerror("Erreur OCR", f"Erreur durant la reconnaissance :\n{str(e)}")
def exporter_donnees_json():
    if not invoice_data:
        messagebox.showerror("Erreur", "Aucune donnée extraite.")
        return
    dossier = dossier_var.get()
    if not dossier:
        messagebox.showerror("Erreur", "Sélectionnez un dossier.")
        return
    nom = f"facture_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    chemin = os.path.join(dossier, nom)
    with open(chemin, "w", encoding="utf-8") as f:
        json.dump(invoice_data, f, indent=4, ensure_ascii=False)
    messagebox.showinfo("Export JSON", f"Données exportées :\n{chemin}")

def exporter_donnees_xml():
    if not invoice_data:
        messagebox.showerror("Erreur", "Aucune donnée extraite.")
        return
    dossier = dossier_var.get()
    if not dossier:
        messagebox.showerror("Erreur", "Sélectionnez un dossier.")
        return
    racine = ET.Element("facture")
    for cle, valeur in invoice_data.items():
        if cle == "lignes_produits":
            produits_elem = ET.SubElement(racine, "produits")
            for produit in valeur:
                ligne_elem = ET.SubElement(produits_elem, "produit")
                for champ, val in produit.items():
                    champ_elem = ET.SubElement(ligne_elem, champ)
                    champ_elem.text = val
        else:
            elem = ET.SubElement(racine, cle)
            elem.text = valeur
    xml_str = minidom.parseString(ET.tostring(racine, encoding="utf-8")).toprettyxml(indent="  ")
    nom = f"facture_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xml"
    chemin = os.path.join(dossier, nom)
    with open(chemin, "w", encoding="utf-8") as f:
        f.write(xml_str)
    messagebox.showinfo("Export XML", f"Fichier XML créé :\n{chemin}")

fenetre = tk.Tk()
fenetre.title("Pipeline de Numérisation GED")
fenetre.geometry("460x400")

dossier_var = tk.StringVar()

tk.Label(fenetre, text="Dossier d'enregistrements pour les scans :").pack(pady=10)
tk.Entry(fenetre, textvariable=dossier_var, width=50).pack()
tk.Button(fenetre, text="Parcourir", command=choisir_dossier).pack(pady=5)
tk.Button(fenetre, text="Numériser et enregistrer", command=lancer_numerisation, bg="#444444", fg="white").pack(pady=10)
tk.Button(fenetre, text="Importer image ou PDF", command=importer_image, bg="#444444", fg="white").pack(pady=5)
tk.Button(fenetre, text="Reconnaissance OCR", command=faire_ocr, bg="#444444", fg="white").pack(pady=10)
tk.Button(fenetre, text="Exporter en JSON", command=exporter_donnees_json, bg="#444444", fg="white").pack(pady=5)
tk.Button(fenetre, text="Exporter en XML", command=exporter_donnees_xml, bg="#444444", fg="white").pack(pady=5)

fenetre.mainloop()
