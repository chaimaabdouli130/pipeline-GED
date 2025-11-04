import pytesseract
pytesseract.pytesseract.tesseract_cmd = r"C:\Tesseract\tesseract.exe"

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
        title="Importer un document ",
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
def faire_ocr():
    global dernier_texte_ocr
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
        messagebox.showinfo("Texte détecté", dernier_texte_ocr if dernier_texte_ocr else "Aucun texte détecté.")
    except Exception as e:
        messagebox.showerror("Erreur OCR", f"Erreur durant la reconnaissance :\n{str(e)}")
def exporter_texte_en_xml():
    global dernier_fichier_xml
    if not dernier_texte_ocr:
        messagebox.showerror("Erreur", "Aucun texte OCR.")
        return
    dossier = dossier_var.get()
    if not dossier:
        messagebox.showerror("Erreur", "Veuillez sélectionner un dossier.")
        return
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    nom_fichier = f"ocr_{timestamp}.xml"
    chemin = os.path.join(dossier, nom_fichier)
    racine = ET.Element("facture")
    texte_elem = ET.SubElement(racine, "facture ")
    texte_elem.text = dernier_texte_ocr
    rough_string = ET.tostring(racine, encoding="utf-8")
    reparsed = minidom.parseString(rough_string)
    pretty_xml = reparsed.toprettyxml(indent="  ")
    with open(chemin, "w", encoding="utf-8") as f:
        f.write(pretty_xml)
    messagebox.showinfo("Export XML", f"Texte exporté à :\n{chemin}")
    dernier_fichier_xml = chemin
def exporter_xml_vers_edifact():
    global dernier_fichier_xml, invoice_data 
    if not dernier_fichier_xml or not os.path.exists(dernier_fichier_xml):
        messagebox.showerror("Erreur", "Aucun fichier XML à convertir.")
        return
    
    dossier = dossier_var.get()
    if not dossier:
        messagebox.showerror("Erreur", "Veuillez sélectionner un dossier.")
        return
    
    try:

        invoice_number = "FCT-2025/0001"
        invoice_date = "20250621" 
        due_date = "20250706"   
        
        supplier = {
            'name': "Chalm Services",
            'address': "45 Avenue de la République",
            'city': "Tunis",
        }
        
        buyer = {
            'name': "Société ABC",
            'address': "12 Rue des Lilas",
            'city': "Paris",
            'postal_code': "75000",
        }
        
        line_items = [
            {
                'item_code': "pfg4568",
                'description': "Scanner Canon DR-F120",
                'quantity': 1,
                'unit_price': "1200.00"
            },
            {
                'item_code': "pfc458",
                'description': "Installation du scanner",
                'quantity': 1,
                'unit_price': "1500.00"
            },
            {
                'item_code': "pfr1226",
                'description': "Support & maintenance 6 mois",
                'quantity': 1,
                'unit_price': "250.00"
            }
        ]
        
        total_amount = "2950.00"
        tax_amount = "0.00"
        
        edifact_lines = []
       
        edifact_lines.append("UNA:+.? '")
        
        current_datetime = datetime.datetime.now().strftime("%y%m%d%H%M")
    
        
        edifact_lines.append("UNH+1+INVOIC:D:96A:UN'")
        
        edifact_lines.append(f"BGM+380+{invoice_number}+9'")
        
        edifact_lines.append(f"DTM+137:{invoice_date}:102'") 
        edifact_lines.append(f"DTM+158:{due_date}:102'")  
        
     
       
        
        for i, item in enumerate(line_items, 1):
            edifact_lines.append(f"LIN+{i}++{item['item_code']}:EN'")
            edifact_lines.append(f"IMD+F++::: {item['description']}'")
            edifact_lines.append(f"QTY+47:{item['quantity']}'")
            edifact_lines.append(f"MOA+203:{item['unit_price']}'")
        
        edifact_lines.append("UNS+S'")
        
        edifact_lines.append(f"MOA+77:{total_amount}'") 
        edifact_lines.append(f"MOA+79:{total_amount}'")  
        
        edifact_lines.append("TAX+7+++:::0'")
        edifact_lines.append(f"MOA+124:{tax_amount}'")
        
        edifact_lines.append("FII+RG+ATTJTNTT::Attijari Bank+TN59 1000 0000 0123 4567 8901'")
        
        edifact_lines.append("UNT+{}+1'".format(len(edifact_lines) + 1))
        edifact_lines.append("UNZ+1+000000001'")
      
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        nom_fichier_edi = f"invoic_{timestamp}.edi"
        chemin_edi = os.path.join(dossier, nom_fichier_edi)
        
        with open(chemin_edi, "w", encoding="utf-8") as f:
            f.write('\n'.join(edifact_lines))
        
        messagebox.showinfo("Export EDIFACT", f"Fichier EDIFACT exporté à :\n{chemin_edi}")
        
    except Exception as e:
        messagebox.showerror("Erreur EDIFACT", f"Erreur lors de la conversion en EDIFACT :\n{str(e)}")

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
tk.Button(fenetre, text="Exporter XML en EDIFACT", command=exporter_xml_vers_edifact, bg="#444444", fg="white").pack(pady=10)
fenetre.mainloop()