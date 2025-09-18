import tabula

tables = tabula.read_pdf("SAENZ RENTERIA CRISTIAN.pdf", pages='all')
print(type(tables))

