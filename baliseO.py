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
from dateutil import parser as dateparser

dernier_image_traitee = None
dernier_texte_ocr = None
dernier_fichier_xml = None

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
    chemin = filedialog.askopenfilename(title="Importer un document", filetypes=[("Images ou PDF", "*.png *.jpg *.jpeg *.tif *.tiff *.pdf")])
    if not chemin:
        return
    if chemin.lower().endswith(('.png', '.jpg', '.jpeg', '.tif', '.tiff')):
        chemin_traite = traiter_image(chemin)
        dernier_image_traitee = chemin_traite
        messagebox.showinfo("Import réussi", f"Image traitée :\n{chemin_traite}")
    elif chemin.lower().endswith('.pdf'):
        try:
            pages = convert_from_path(chemin, dpi=300)
            dernier_chemin = ""
            for i, page in enumerate(pages):
                img_path = os.path.join(os.path.dirname(chemin), f"{os.path.splitext(os.path.basename(chemin))[0]}_page{i+1}.png")
                page.save(img_path, "PNG")
                chemin_traite = traiter_image(img_path)
                dernier_chemin = chemin_traite
            dernier_image_traitee = dernier_chemin
            messagebox.showinfo("Import PDF", "Pages prêtes pour OCR.")
        except Exception as e:
            messagebox.showerror("Erreur PDF", f"Erreur PDF :\n{str(e)}")

def faire_ocr():
    global dernier_texte_ocr
    if not dernier_image_traitee:
        messagebox.showerror("Erreur", "Aucune image traitée.")
        return
    try:
        texte = pytesseract.image_to_string(Image.open(dernier_image_traitee), lang='fra+eng+ara')
        dernier_texte_ocr = texte.strip()
        messagebox.showinfo("Texte détecté", dernier_texte_ocr[:1000])
    except Exception as e:
        messagebox.showerror("Erreur OCR", f"Erreur OCR :\n{str(e)}")

def extraire_infos_facture(texte):
    data = {
        "invoice_number": "",
        "date": "",
        "due_date": "",
        "client_name": "",
        "client_address": "",
        "client_email": "",
        "client_tva": "",
        "total": "0.00",
        "lines": []
    }
    lignes = texte.split("\n")
    for ligne in lignes:
        ligne = ligne.strip()
        if not ligne:
            continue
        if "FCT-" in ligne:
            data["invoice_number"] = ligne.strip()
        if re.search(r"\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}-\d{2}-\d{2}", ligne):
            try:
                date_val = dateparser.parse(ligne, dayfirst=True, fuzzy=True)
                if not data["date"]:
                    data["date"] = date_val.strftime("%Y%m%d")
                else:
                    data["due_date"] = date_val.strftime("%Y%m%d")
            except:
                pass
        if "@" in ligne:
            data["client_email"] = ligne.strip()
        if re.search(r"FR\d{9,13}|TN\d{9,13}", ligne):
            data["client_tva"] = ligne.strip()
        if "Société" in ligne or "SARL" in ligne or "Services" in ligne:
            data["client_name"] = ligne.strip()
        if re.search(r"\d{1,3} [a-zA-ZÀ-ÿ ]+(rue|avenue|bd|route|impasse)", ligne, re.IGNORECASE):
            data["client_address"] = ligne.strip()
        if any(x in ligne.lower() for x in ["scanner", "installation", "maintenance"]):
            prix_match = re.findall(r"\d{2,}[.,]\d{2}", ligne)
            prix = prix_match[-1].replace(",", ".") if prix_match else ""
            data["lines"].append({"reference": "", "description": ligne, "quantity": 1, "unit_price": prix})
        if "total" in ligne.lower():
            montant = re.findall(r"\d+[.,]\d{2,3}", ligne)
            if montant:
                data["total"] = montant[-1].replace(",", ".")
    return data

def exporter_texte_en_xml():
    global dernier_fichier_xml, dernier_texte_ocr
    if not dernier_texte_ocr:
        messagebox.showerror("Erreur", "Aucun texte OCR.")
        return
    dossier = dossier_var.get()
    if not dossier:
        messagebox.showerror("Erreur", "Veuillez sélectionner un dossier.")
        return
    data = extraire_infos_facture(dernier_texte_ocr)
    racine = ET.Element("facture")
    ET.SubElement(racine, "numero").text = data["invoice_number"]
    ET.SubElement(racine, "date_facture").text = data["date"]
    ET.SubElement(racine, "date_echeance").text = data.get("due_date", "")
    client = ET.SubElement(racine, "client")
    ET.SubElement(client, "nom").text = data["client_name"]
    ET.SubElement(client, "adresse").text = data["client_address"]
    ET.SubElement(client, "email").text = data["client_email"]
    ET.SubElement(client, "tva").text = data["client_tva"]
    produits = ET.SubElement(racine, "produits")
    for ligne in data["lines"]:
        ligne_elem = ET.SubElement(produits, "ligne")
        ET.SubElement(ligne_elem, "reference").text = ligne.get("reference", "")
        ET.SubElement(ligne_elem, "description").text = ligne.get("description", "")
        ET.SubElement(ligne_elem, "quantite").text = str(ligne.get("quantity", "1"))
        ET.SubElement(ligne_elem, "prix_unitaire").text = ligne.get("unit_price", "")
    total_elem = ET.SubElement(racine, "total")
    ET.SubElement(total_elem, "montant_ht").text = data["total"]
    ET.SubElement(total_elem, "taxes").text = "0.000"
    ET.SubElement(total_elem, "montant_ttc").text = data["total"]
    pretty = minidom.parseString(ET.tostring(racine, encoding="utf-8")).toprettyxml(indent="  ")
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    chemin = os.path.join(dossier, f"facture_{timestamp}.xml")
    with open(chemin, "w", encoding="utf-8") as f:
        f.write(pretty)
    dernier_fichier_xml = chemin
    messagebox.showinfo("Export XML", f"Facture exportée :\n{chemin}")

fenetre = tk.Tk()
fenetre.title("Pipeline de Numérisation GED")
fenetre.geometry("460x320")

dossier_var = tk.StringVar()

tk.Label(fenetre, text="Dossier d'enregistrements pour les scans :").pack(pady=10)
tk.Entry(fenetre, textvariable=dossier_var, width=50).pack()
tk.Button(fenetre, text="Parcourir", command=choisir_dossier).pack(pady=5)
tk.Button(fenetre, text="Numériser et enregistrer", command=lancer_numerisation, bg="#444444", fg="white").pack(pady=10)
tk.Button(fenetre, text="Importer image ou PDF", command=importer_image, bg="#444444", fg="white").pack(pady=5)
tk.Button(fenetre, text="Reconnaissance OCR", command=faire_ocr, bg="#444444", fg="white").pack(pady=10)
tk.Button(fenetre, text="Exporter en XML", command=exporter_texte_en_xml, bg="#444444", fg="white").pack(pady=10)

fenetre.mainloop()