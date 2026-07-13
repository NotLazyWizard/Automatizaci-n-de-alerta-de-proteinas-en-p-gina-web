#Automatización con Python "Alerta de Oferta en Evolution Real Proteina 2800 g"

from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import requests
from bs4 import BeautifulSoup
import pandas as pd
import smtplib
import os
import os
import schedule, time

links = {
    "Chocolate": "https://www.evolutionreal.mx/products/wp100-proteina-de-suero-de-leche-2800-gramos?variant=39802869284929",
    "Frapuccino": "https://www.evolutionreal.mx/products/wp100-proteina-de-suero-de-leche-2800-gramos?variant=39802869317697",
    "Fresa": "https://www.evolutionreal.mx/products/wp100-proteina-de-suero-de-leche-2800-gramos?variant=39802867482689",
    "Natural": "https://www.evolutionreal.mx/products/wp100-proteina-de-suero-de-leche-2800-gramos?variant=39802890125377",
    "Vainilla": "https://www.evolutionreal.mx/products/wp100-proteina-de-suero-de-leche-2800-gramos?variant=39802869350465"
}

mi_correo = "CORREO_PRINCIPAL"
destinatario = ["DESTINATARIOS"]
contraseña = "CREDENCIALES_VALIDAS"

def oferta(links, mi_correo, destinatario, contraseña):

    en_oferta = []
    descuento = []
    precios = []
    urls = []

    for sabor, link in links.items():
        carga = requests.get(link)
        if carga.status_code == 200:
            print(f"Conexión exitosa con página de proteína {sabor}")

            soup = BeautifulSoup(carga.content, "html.parser")


            ofert_tag = soup.find("div", class_="sale-badge badge")

            if ofert_tag is not None:
                print(f"La proteína {sabor} está en oferta.")
                en_oferta.append(sabor)

                descuento_text = ofert_tag.text.strip()
                descuento.append(descuento_text)


                precio_tag = soup.select_one("#ProductPrice span")
                if precio_tag:
                    precios.append(precio_tag.text.strip())
                    urls.append(link)
                else:
                    print(f"No se pudo encontrar el precio para la proteína {sabor}")

        else:
                print(f"Error al conectar con proteína {sabor}: Status code {carga.status_code}")

    tabla = pd.DataFrame({
        "Proteína": en_oferta,
        "Descuento": descuento,
        "Precio con Descuento": precios,
        "URL": urls
    })


    with pd.ExcelWriter("Proteinas_Evolution_En_Oferta.xlsx", engine="xlsxwriter") as writer:
        tabla.to_excel(writer, sheet_name="Ofertas", index=False)
    print("Datos guardados en 'Proteinas_Evolution_En_Oferta.xlsx'") 


    if not tabla.empty:
         msg = MIMEMultipart()
         msg["Subject"] = "Proteínas en Oferta - Evolution Real"
         msg["From"] = mi_correo
         msg["To"] = ", ".join(destinatario)

         texto = "Revisa las últimas ofertas de proteína 2,800 g en Evolution Real!"
         msg.attach(MIMEText(texto))


         excel_path = "Proteinas_Evolution_En_Oferta.xlsx"
         if os.path.exists(excel_path):
             with open(excel_path, "rb") as f:
                 excel_attachment = MIMEApplication(f.read(), _subtype="xlsx")
                 excel_attachment.add_header('Content-Disposition',
                                             'attachment', filename=os.path.basename(excel_path))
                 msg.attach(excel_attachment)
             print(f"Archivo {excel_path} adjuntado al correo.")
         else:
             print(f"Advertencia: No se encontró el archivo {excel_path} para adjuntar.")  

         try: 
             with smtplib.SMTP("smtp.gmail.com", 587) as server:
                server.starttls()
                server.login(mi_correo, contraseña) 
                server.send_message(msg)
             print("Correo enviado exitosamente con el archivo adjunto.")
         except Exception as e:
             print(f"Error al enviar correo: {e}")




oferta(links, mi_correo, destinatario, contraseña)

schedule.every().day.at("10:30").do(oferta, links, mi_correo, destinatario, contraseña)

while True:
    schedule.run_pending()
    time.sleep(3600)

print("Proceso completado")