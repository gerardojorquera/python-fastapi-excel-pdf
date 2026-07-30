from fastapi import FastAPI, Form, Request
from fastapi.responses import JSONResponse, FileResponse
from fastapi.templating import Jinja2Templates
from fastapi.middleware.cors import CORSMiddleware
import openpyxl
import os
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter

app = FastAPI()
templates = Jinja2Templates(directory="templates") # Plantillas para renderizar HTML

# Permitir CORS para que el formulario HTML pueda enviar datos
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # O tus URLs específicas
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],  # <--- Asegúrate de que tenga la "s" al final
)

# Agrega esto para probar que funciona
@app.get("/")
def read_root():
    return {"status": "Servidor corriendo exitosamente!!!"}

@app.get("/formulario")
def mostrar_formulario(request: Request):
    # Al pasar 'request' de primero, FastAPI sabe que debe renderizar el HTML
    return templates.TemplateResponse(request, "formulario.html")

@app.post("/guardar-cliente")
async def guardar_cliente(
    nombre: str = Form(...),
    correo: str = Form(...),
    servicio: str = Form(...)
):
    """
    Registra un nuevo cliente en el sistema.
    Recibe los datos del formulario y los escribe en el archivo Excel.
    """
     
    archivo = "clientes.xlsx"
    print(nombre + "/" + correo + "/" + servicio)

    if os.path.exists(archivo):
        wb = openpyxl.load_workbook(archivo)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Nombre", "Correo", "Servicio"])

    ws.append([nombre, correo, servicio])
    wb.save(archivo)

    return JSONResponse({"mensaje": "Cliente guardado exitosamente", "Nombre ": nombre })

@app.get("/generar-reporte")
def generar_reporte():
    archivo_excel = "clientes.xlsx"
    archivo_pdf = "reporte_clientes.pdf"

    wb = openpyxl.load_workbook(archivo_excel)
    ws = wb.active

    c = canvas.Canvas(archivo_pdf, pagesize=letter)
    c.setFont("Helvetica", 20)
    c.drawString(50, 760, "Reporte de clientes")
    c.setFont("Helvetica", 12)
    c.drawString(50, 720, "Nombre | Correo | Servicio")

    c.setFont("Helvetica", 12)
    y = 700

    for fila in ws.iter_rows(min_row=2, values_only=True):
        nombre, correo, servicio = fila
        c.drawString(50, y , f"{nombre} | {correo} | {servicio}")
        y -= 20

        if y < 50:
            c.showPage()
            y = 720

    c.save()
    # return FileResponse(archivo_pdf, media_type="application/pdf")
        # El parámetro filename activa la descarga automática en el navegador
    return FileResponse(
        archivo_pdf, 
        media_type="application/pdf", 
        filename="reporte_final_clientes.pdf"
    )