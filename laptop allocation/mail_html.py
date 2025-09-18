import win32com.client as client
from pathlib import Path
import pandas as pd

# --- Configuración ---
XLSX = Path("laptop allocation/lista.xlsx").resolve()        # tu archivo Excel
DOC_IMG = Path("laptop allocation/document.png").resolve()   # QR 1
ACC_IMG = Path("laptop allocation/acceptance.png").resolve() # QR 2

# CC y BCC fijos (opcional)
CC = "cristian344@live.com.mx"
BCC = "cristian344@live.com.mx"

# --- Cargar Excel ---
df = pd.read_excel(XLSX, sheet_name=0)
df = df.fillna("")  # evitar NaN

# Aseguramos que estén las columnas correctas
req_cols = ["CandidateName", "Hexaware e-mail", "Laptop Serial No", "Make / Model"]
missing = [c for c in req_cols if c not in df.columns]
if missing:
    raise ValueError(f"Faltan columnas en el Excel: {missing}")

# --- Outlook ---
outlook = client.Dispatch("Outlook.Application")

# --- Loop por candidato ---
for row in df[req_cols].itertuples(index=False):
    name, hexaware_email, serial, make = row

    if not hexaware_email:  # saltar si no hay correo
        continue

    # Crear correo
    msg = outlook.CreateItem(0)
    msg.To = str(hexaware_email).strip()   # <<<<<< usa Hexaware e-mail
    msg.CC = CC
    msg.BCC = BCC
    msg.Subject = f"Laptop Allocation - {name}"

    # Adjuntar imágenes (QR) con CID
    att1 = msg.Attachments.Add(str(DOC_IMG))
    att1.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", "doc1")
    att2 = msg.Attachments.Add(str(ACC_IMG))
    att2.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", "acc1")

    # Tabla con datos de este candidato
    html_table = f"""
      <table style="border-collapse:collapse; font-family:Calibri,Arial; font-size:12px;">
        <thead>
          <tr>
            <th style="border:1px solid #ccc; padding:6px; background:#f2f2f2; text-align:left;">Serial Number</th>
            <th style="border:1px solid #ccc; padding:6px; background:#f2f2f2; text-align:left;">Make / Model</th>
            <th style="border:1px solid #ccc; padding:6px; background:#f2f2f2; text-align:left;">Candidate Name</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td style="border:1px solid #ccc; padding:6px;">{serial}</td>
            <td style="border:1px solid #ccc; padding:6px;">{make}</td>
            <td style="border:1px solid #ccc; padding:6px;">{name}</td>
          </tr>
        </tbody>
      </table>
    """

    # HTML del cuerpo
    html_body = f"""
    <div style="font-family:Calibri,Arial; font-size:12pt;">
      <p>Dear <b>{name}</b>,<br>
         We have prepared a laptop computer for you.<br>
         <b>To finish with your laptop allocation process, please help us to complete your asset acceptance.</b>
      </p>

      <!-- QR lado a lado -->
      <table style="margin:10px 0; border-spacing:8px; text-align:center;">
        <tr>
          <td style="padding:0 8px;">
            <b>Documents</b><br>
            <img src="cid:doc1" width="100" height="100"><br>
          </td>
          <td style="padding:0 8px;">
            <b>Laptop Acceptance</b><br>
            <img src="cid:acc1" width="100" height="100"><br>
          </td>
        </tr>
      </table>

      <p><b>Allocation details</b></p>
      {html_table}

      <p><b>Please find some suggestions for the correct use of the system.</b></p>
      <ul>
        <li>System is protected with password on Power on and hard drive encryption. Both are “Hexaware”, case sensitive.</li>
      </ul>

      <p>If you face any issue or have a new IT related requirement, please contact us through:</p>
      <ul>
        <li>AskGenie: https://askgenie.hexaware.com/sp</li>
        <li>E-mail: Globalserviced@hexaware.com</li>
        <li>Call: 5592262856</li>
        <li>Chat: MS Teams Global Service Desk</li>
      </ul>
    </div>
    """
    msg.HTMLBody = html_body

    # --- Mostrar o enviar ---
    # msg.Display()   # ver antes de mandar
    msg.Send()    # descomenta para enviar directo
