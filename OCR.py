import pytesseract
pytesseract.pytesseract.tesseract_cmd = r"C:\Tesseract\tesseract.exe"

import tkinter as tk
from tkinter import filedialog, messagebox
import comtypes.client
from PIL import Image
import os
import cv2
import numpy as np
from pdf2image import convert_from_path
dernier_chemin_image_traitee = None

def traiter_image(path_image):
    import cv2
    import os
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
    global dernier_chemin_image_traitee

    dossier = dossier_var.get()
    if not dossier:
        messagebox.showinfo("Succès", f"Scan terminé : {nom_fichier_image}")
        return


    try:
        wia = comtypes.client.CreateObject("WIA.CommonDialog")
        image = wia.ShowAcquireImage(FormatID="{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}")
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        nom_fichier_image = "scan_{timestamp}.png"
        chemin_image = os.path.join(dossier, nom_fichier_image)
        image.SaveFile(chemin_image)

        chemin_image_traitee = traiter_image(chemin_image)
        dernier_chemin_image_traitee = chemin_image_traitee  

        try:
            img = Image.open(chemin_image)
            img.verify()
        except Exception:
            messagebox.showwarning("Image", "L'image est peut-être corrompue :")

       

        messagebox.showinfo("Succès", "Scan terminé. : {nom_fichier_image}\nJSON : {os.path.basename(chemin_json)}")

    except Exception :
        messagebox.showerror("Erreur", "Erreur de numérisation :\n{str(e)}")

def importer_image():
    global dernier_chemin_image_traitee

    chemin = filedialog.askopenfilename(
        title="Importer un document déjà numérisé",
        filetypes=[("Fichiers image ou PDF", "*.png *.jpg *.jpeg *.tif *.tiff *.pdf")]
    )
    if not chemin:
        return

    if chemin.lower().endswith(('.png', '.jpg', '.jpeg', '.tif', '.tiff')):
        chemin_traite = traiter_image(chemin)
        dernier_chemin_image_traitee = chemin_traite
        messagebox.showinfo("Import réussi", f"Image traitée :\n{chemin_traite}")

    elif chemin.lower().endswith('.pdf'):
        pages = convert_from_path(chemin, dpi=300)
        for i, page in enumerate(pages):
            img_path = chemin.replace(".pdf", f"_page{i+1}.png")
            page.save(img_path, "PNG")
            chemin_traite = traiter_image(img_path)
            dernier_chemin_image_traitee = chemin_traite 
        messagebox.showinfo("Import PDF", f"{len(pages)} pages traitées")

def faire_ocr():
    if not dernier_chemin_image_traitee:
        messagebox.showerror("erreur")
        return

    try:
        texte = pytesseract.image_to_string(Image.open(dernier_chemin_image_traitee ), lang='fra+ara+frk')
        messagebox.showinfo("texte détecté", texte if texte.strip() else "Aucun texte détecté.")
    except Exception :
        messagebox.showerror("Erreur OCR", "Erreur durant la reconnaissance :")

fenetre = tk.Tk()
fenetre.title("Pipeline de Numérisation GED")
fenetre.geometry("460x250")

dossier_var = tk.StringVar()

tk.Label(fenetre, text="Dossier d'enregistrements pour les scans :").pack(pady=10)
tk.Entry(fenetre, textvariable=dossier_var, width=50).pack()
tk.Button(fenetre, text="Parcourir", command=choisir_dossier).pack(pady=5)
tk.Button(fenetre, text=" Numériser et enregistrer", command=lancer_numerisation, bg="#444444", fg="white").pack(pady=10)
tk.Button(fenetre, text=" Importer image", command=importer_image, bg="#444444", fg="white").pack(pady=5)
tk.Button(fenetre, text=" texte OCR", command=faire_ocr, bg="#444444", fg="white").pack(pady=10)
fenetre.mainloop()

