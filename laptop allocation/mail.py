import win32com.client as client
outlook = client.Dispatch("Outlook.Application")
message = outlook.CreateItem(0)
message.Display()
message.To = "belenasenetp@gmail.com"
message.CC = "cristian344@live.com.mx"
message.BCC = "cristian344@live.com.mx"
message.Subject = "Esto es un test!"
message.Body = "Hola, espero te llegue este correo"
message.Save()
message.Send()