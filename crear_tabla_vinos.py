# -*- coding: utf-8 -*-
"""
Crea (o REHACE) el Excel 'tabla_vinos.xlsx' con toda la lista de vinos.

⚠️ OJO: este script SOBREESCRIBE el Excel con la lista de aquí abajo.
Úsalo para tener una base de partida limpia. A partir de ahí, edita el
Excel a mano y usa solo 'python convertir_excel.py' para actualizar la API.

    python crear_tabla_vinos.py
    python convertir_excel.py
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

CARPETA = Path(__file__).parent
ARCHIVO = CARPETA / "tabla_vinos.xlsx"

CABECERA = ["Nombre", "Bodega", "D.O.", "Tipo", "Uvas", "Crianza", "Añada",
            "Graduación", "Temperatura", "Maridajes", "Alérgenos", "Vegano",
            "Precio", "Notas"]

VINOS = [
    # ===================== TINTOS =====================
    ["Marqués de Riscal Reserva", "Marqués de Riscal", "Rioja", "Tinto", "Tempranillo, Graciano, Mazuelo", "Reserva", 2018, 14, "16-18 ºC", "Cordero asado, quesos curados, carnes rojas", "Sulfitos", "No", "15-20 €", "Notas de fruta roja madura, vainilla y especias. Taninos suaves."],
    ["Viña Tondonia Reserva", "López de Heredia", "Rioja", "Tinto", "Tempranillo, Garnacha, Graciano, Mazuelo", "Reserva", 2011, 13, "16-18 ºC", "Caza, guisos, setas", "Sulfitos", "No", "25-35 €", "Vino clásico y elegante, larga crianza en barrica."],
    ["Pesquera Crianza", "Tinto Pesquera", "Ribera del Duero", "Tinto", "Tempranillo", "Crianza", 2020, 14.5, "16-18 ºC", "Lechazo, embutidos, carnes a la brasa", "Sulfitos", "No", "18-24 €", "Potente y con cuerpo, fruta negra y tostados."],
    ["Vega Sicilia Único", "Vega Sicilia", "Ribera del Duero", "Tinto", "Tempranillo, Cabernet Sauvignon", "Gran Reserva", 2012, 14, "17-18 ºC", "Caza mayor, carnes nobles", "Sulfitos", "No", "350-450 €", "Uno de los grandes vinos de España. Complejo y longevo."],
    ["Marqués de Cáceres Rosado", "Marqués de Cáceres", "Rioja", "Rosado", "Tempranillo, Garnacha", "Joven", 2023, 13, "8-10 ºC", "Arroces, ensaladas, aperitivos", "Sulfitos", "Sí", "7-10 €", "Rosado fresco, fruta roja y final ligero."],
    ["Ramón Bilbao Crianza", "Ramón Bilbao", "Rioja", "Tinto", "Tempranillo", "Crianza", 2020, 14, "16-18 ºC", "Pasta, pizza, carnes blancas", "Sulfitos", "No", "9-13 €", "Equilibrado y fácil de beber, gran relación calidad-precio."],
    ["Mas La Plana", "Familia Torres", "Penedès", "Tinto", "Cabernet Sauvignon", "Reserva", 2018, 14.5, "16-18 ºC", "Solomillo, cordero, quesos curados", "Sulfitos", "No", "40-55 €", "Cabernet de gran estructura, fruta negra y cedro."],

    # ===================== ESPUMOSOS =====================
    ["Juvé y Camps Reserva de la Familia", "Juvé y Camps", "Cava", "Espumoso", "Macabeo, Xarel·lo, Parellada", "Gran Reserva", 2019, 12, "6-8 ºC", "Aperitivos, marisco, celebraciones", "Sulfitos", "No", "18-24 €", "Cava de larga crianza, burbuja fina y elegante."],

    # ===================== DULCES =====================
    ["Pedro Ximénez Solera", "González Byass", "Jerez", "Dulce", "Pedro Ximénez", "Solera", "S/A", 15, "12-14 ºC", "Postres, chocolate, helados, foie", "Sulfitos", "Sí", "12-18 €", "Dulce y untuoso, notas de pasas, higos y café."],

    # ===================== BLANCOS: Rías Baixas (Albariño) =====================
    ["Martín Códax", "Martín Códax", "Rías Baixas", "Blanco", "Albariño", "Joven", 2023, 12.5, "8-10 ºC", "Marisco, pescado, sushi", "Sulfitos", "Sí", "9-13 €", "Fresco y aromático, notas cítricas y de manzana verde."],
    ["Pazo de Señoráns", "Pazo de Señoráns", "Rías Baixas", "Blanco", "Albariño", "Joven", 2022, 13, "8-10 ºC", "Almejas, ostras, pescado a la plancha", "Sulfitos", "Sí", "14-18 €", "Albariño de referencia, mineral y con buena acidez."],
    ["Pazo de Fefiñanes Albariño", "Bodegas del Palacio de Fefiñanes", "Rías Baixas", "Blanco", "Albariño", "Joven", 2023, 13, "8-10 ºC", "Marisco, pescado blanco, almejas", "Sulfitos", "Sí", "16-22 €", "Albariño clásico y elegante, fruta blanca y final salino."],
    ["Terras Gauda", "Terras Gauda", "Rías Baixas", "Blanco", "Albariño, Loureiro, Caíño Blanco", "Joven", 2023, 13, "8-10 ºC", "Mariscos, pescados a la plancha, sushi", "Sulfitos", "Sí", "14-19 €", "Aromático y complejo por la mezcla de uvas, notas florales y cítricas."],
    ["Mar de Frades", "Mar de Frades", "Rías Baixas", "Blanco", "Albariño", "Joven", 2023, 12.5, "8-10 ºC", "Ostras, marisco, ceviche", "Sulfitos", "Sí", "15-20 €", "Fresco y atlántico, con la botella azul característica."],
    ["Paco & Lola", "Paco & Lola", "Rías Baixas", "Blanco", "Albariño", "Joven", 2023, 12.5, "8-10 ºC", "Pescado, marisco, aperitivos", "Sulfitos", "Sí", "11-15 €", "Albariño moderno, afrutado y fácil de beber."],
    ["Fillaboa Albariño", "Bodegas Fillaboa", "Rías Baixas", "Blanco", "Albariño", "Joven", 2022, 13, "8-10 ºC", "Pescado blanco, arroces de marisco", "Sulfitos", "Sí", "13-18 €", "Mineral y con buena acidez, de la subzona del Condado do Tea."],
    ["Lagar de Cervera", "La Rioja Alta", "Rías Baixas", "Blanco", "Albariño", "Joven", 2023, 13, "8-10 ºC", "Marisco, pescado, quesos frescos", "Sulfitos", "Sí", "12-16 €", "Albariño fino y aromático, fruta de hueso y flores blancas."],
    ["Pazo Barrantes Albariño", "Pazo Barrantes", "Rías Baixas", "Blanco", "Albariño", "Joven", 2022, 13, "8-10 ºC", "Marisco, pescados nobles", "Sulfitos", "Sí", "18-24 €", "Albariño de finca, elegante y con potencial de guarda."],
    ["Pazo Señoráns Selección de Añada", "Pazo de Señoráns", "Rías Baixas", "Blanco", "Albariño", "Crianza sobre lías", 2016, 13, "9-11 ºC", "Pescados nobles, aves", "Sulfitos", "Sí", "30-40 €", "Albariño de larga crianza sobre lías, complejo y longevo."],
    ["Nora", "Viña Nora", "Rías Baixas", "Blanco", "Albariño", "Joven", 2023, 13, "8-10 ºC", "Marisco, pescado, sushi", "Sulfitos", "Sí", "11-15 €", "Albariño aromático y fresco del Condado do Tea."],

    # ===================== BLANCOS: Rueda (Verdejo) =====================
    ["Protos Verdejo", "Protos", "Rueda", "Blanco", "Verdejo", "Joven", 2023, 13, "8-10 ºC", "Pescado, ensaladas, quesos frescos", "Sulfitos", "Sí", "8-12 €", "Verdejo aromático con notas de hinojo y fruta tropical."],
    ["José Pariente Verdejo", "José Pariente", "Rueda", "Blanco", "Verdejo", "Joven", 2023, 13, "8-10 ºC", "Pescado, ensaladas, espárragos", "Sulfitos", "Sí", "10-14 €", "Verdejo de referencia, aromático con notas de hinojo y fruta tropical."],
    ["Naia", "Naia", "Rueda", "Blanco", "Verdejo", "Joven", 2023, 13, "8-10 ºC", "Pescado blanco, mariscos, quesos frescos", "Sulfitos", "Sí", "9-13 €", "Verdejo fresco y expresivo, gran relación calidad-precio."],
    ["Marqués de Riscal Rueda", "Marqués de Riscal", "Rueda", "Blanco", "Verdejo, Sauvignon Blanc", "Joven", 2023, 13, "8-10 ºC", "Aperitivos, pescado, ensaladas", "Sulfitos", "Sí", "7-10 €", "Blanco fresco y ligero, muy popular y versátil."],
    ["Belondrade y Lurton", "Belondrade", "Rueda", "Blanco", "Verdejo", "Fermentado en barrica", 2021, 13.5, "10-12 ºC", "Pescados grasos, aves, arroces cremosos", "Sulfitos", "Sí", "28-38 €", "Verdejo fermentado en barrica, untuoso y con gran capacidad de guarda."],
    ["Shaya", "Shaya", "Rueda", "Blanco", "Verdejo", "Joven", 2023, 13, "8-10 ºC", "Pescado, sushi, comida asiática", "Sulfitos", "Sí", "9-13 €", "Verdejo de viñas viejas, intenso y mineral."],
    ["Menade Verdejo", "Menade", "Rueda", "Blanco", "Verdejo", "Joven", 2023, 13, "8-10 ºC", "Pescado, verduras, ensaladas", "Sulfitos", "Sí", "9-12 €", "Verdejo ecológico, fresco y aromático."],
    ["Palacio de Bornos Verdejo", "Palacio de Bornos", "Rueda", "Blanco", "Verdejo", "Joven", 2023, 13, "8-10 ºC", "Aperitivos, pescado, marisco", "Sulfitos", "Sí", "6-9 €", "Verdejo clásico de Rueda, fácil y refrescante."],
    ["Bornos Verdejo Fermentado en Barrica", "Palacio de Bornos", "Rueda", "Blanco", "Verdejo", "Fermentado en barrica", 2021, 13.5, "10-12 ºC", "Aves, pescados en salsa", "Sulfitos", "Sí", "12-16 €", "Verdejo con crianza en barrica, untuoso y tostado."],
    ["Ossian", "Ossian Vides y Vinos", "Vino de la Tierra de Castilla y León", "Blanco", "Verdejo", "Fermentado en barrica", 2021, 13.5, "10-12 ºC", "Pescados grasos, aves, setas", "Sulfitos", "Sí", "20-28 €", "Verdejo de viñas prefiloxéricas, complejo y con crianza."],

    # ===================== BLANCOS: Valdeorras (Godello) =====================
    ["As Sortes", "Rafael Palacios", "Valdeorras", "Blanco", "Godello", "Fermentado en barrica", 2021, 13.5, "10-12 ºC", "Pescados grasos, aves, setas", "Sulfitos", "Sí", "35-45 €", "Godello de altura, mineral y complejo, uno de los mejores blancos de España."],
    ["Louro do Bolo", "Rafael Palacios", "Valdeorras", "Blanco", "Godello", "Joven", 2022, 13, "9-11 ºC", "Pescado, marisco, arroces", "Sulfitos", "Sí", "14-18 €", "Godello fresco y mineral, entrada perfecta al estilo de Valdeorras."],
    ["Guitián Godello", "Bodegas La Tapada", "Valdeorras", "Blanco", "Godello", "Joven", 2022, 13, "9-11 ºC", "Pescado blanco, marisco", "Sulfitos", "Sí", "12-16 €", "Godello clásico, fruta de hueso y final mineral."],
    ["Godeval", "Godeval", "Valdeorras", "Blanco", "Godello", "Joven", 2022, 13, "9-11 ºC", "Pescado, mariscos, quesos", "Sulfitos", "Sí", "11-15 €", "Pionero del Godello, equilibrado y aromático."],
    ["Avancia Cuvée de O", "Avancia", "Valdeorras", "Blanco", "Godello", "Joven", 2022, 13.5, "9-11 ºC", "Pescados grasos, aves", "Sulfitos", "Sí", "13-17 €", "Godello de viñas viejas, potente y con cuerpo."],
    ["Gaba do Xil Godello", "Telmo Rodríguez", "Valdeorras", "Blanco", "Godello", "Joven", 2022, 13, "9-11 ºC", "Pescado, marisco, arroces", "Sulfitos", "Sí", "10-14 €", "Godello accesible y mineral, muy bien hecho."],

    # ===================== BLANCOS: Ribeiro =====================
    ["Viña Costeira", "Viña Costeira", "Ribeiro", "Blanco", "Treixadura, Godello, Albariño", "Joven", 2023, 12.5, "8-10 ºC", "Pescado, marisco, empanada gallega", "Sulfitos", "Sí", "7-10 €", "Blanco gallego fresco y afrutado a base de Treixadura."],
    ["Coto de Gomariz", "Coto de Gomariz", "Ribeiro", "Blanco", "Treixadura, Godello, Loureira, Albariño", "Joven", 2022, 13, "8-10 ºC", "Pescado, aves, quesos", "Sulfitos", "Sí", "12-16 €", "Blanco de mezcla de variedades autóctonas, complejo y mineral."],

    # ===================== BLANCOS: Rioja =====================
    ["Viña Tondonia Blanco Reserva", "López de Heredia", "Rioja", "Blanco", "Viura, Malvasía", "Reserva", 2011, 12.5, "10-12 ºC", "Aves, pescados en salsa, setas, quesos", "Sulfitos", "Sí", "30-45 €", "Blanco clásico de larga crianza en barrica, oxidativo y único en el mundo."],
    ["Capellanía", "Marqués de Murrieta", "Rioja", "Blanco", "Viura", "Reserva", 2019, 13.5, "10-12 ºC", "Pescados, arroces, aves", "Sulfitos", "Sí", "20-28 €", "Viura de viñas viejas con crianza, untuoso y elegante."],
    ["Monopole", "CVNE", "Rioja", "Blanco", "Viura", "Joven", 2022, 12.5, "8-10 ºC", "Aperitivos, pescado, marisco", "Sulfitos", "Sí", "8-12 €", "Blanco clásico de Rioja, fresco y muy versátil."],
    ["Placet Valtomelloso", "Palacios Remondo", "Rioja", "Blanco", "Viura", "Joven", 2021, 13, "9-11 ºC", "Pescados grasos, aves, arroces", "Sulfitos", "Sí", "14-18 €", "Viura ecológica con cierta crianza, mineral y con cuerpo."],

    # ===================== BLANCOS: Penedès / Catalunya =====================
    ["Viña Sol", "Familia Torres", "Catalunya", "Blanco", "Parellada", "Joven", 2023, 11.5, "8-10 ºC", "Aperitivos, ensaladas, pescado", "Sulfitos", "Sí", "6-9 €", "Blanco ligero y fresco, un clásico del aperitivo."],
    ["Fransola", "Familia Torres", "Penedès", "Blanco", "Sauvignon Blanc, Parellada", "Fermentado en barrica", 2021, 13, "10-12 ºC", "Pescados, mariscos, aves", "Sulfitos", "Sí", "18-24 €", "Sauvignon Blanc de altura, aromático y con paso por barrica."],
    ["Jean Leon Chardonnay", "Jean Leon", "Penedès", "Blanco", "Chardonnay", "Fermentado en barrica", 2021, 13.5, "10-12 ºC", "Aves, pescados grasos, pasta cremosa", "Sulfitos", "Sí", "16-22 €", "Chardonnay con crianza, mantecoso y con notas tostadas."],
    ["Albet i Noya Xarel·lo", "Albet i Noya", "Penedès", "Blanco", "Xarel·lo", "Joven", 2023, 12.5, "8-10 ºC", "Pescado, arroces, verduras", "Sulfitos", "Sí", "9-13 €", "Xarel·lo ecológico, fresco con notas de hinojo y fruta blanca."],

    # ===================== BLANCOS: Somontano =====================
    ["Enate Chardonnay 234", "Enate", "Somontano", "Blanco", "Chardonnay", "Joven", 2023, 13, "8-10 ºC", "Pescado, aves, pasta", "Sulfitos", "Sí", "8-11 €", "Chardonnay joven y fresco, fruta blanca y final ligero."],
    ["Viñas del Vero Gewürztraminer", "Viñas del Vero", "Somontano", "Blanco", "Gewürztraminer", "Joven", 2023, 13, "8-10 ºC", "Comida asiática, foie, quesos azules", "Sulfitos", "Sí", "9-13 €", "Muy aromático, notas de lichi y rosas, ligeramente goloso."],

    # ===================== BLANCOS: Navarra =====================
    ["Chivite Colección 125 Blanco", "Bodegas Chivite", "Navarra", "Blanco", "Chardonnay", "Fermentado en barrica", 2020, 13.5, "10-12 ºC", "Pescados nobles, aves, arroces", "Sulfitos", "Sí", "22-30 €", "Chardonnay de gran nivel, cremoso y elegante con crianza fina."],

    # ===================== BLANCOS: Txakoli =====================
    ["Txomin Etxaniz", "Txomin Etxaniz", "Getariako Txakolina", "Blanco", "Hondarrabi Zuri", "Joven", 2023, 11, "7-9 ºC", "Pintxos, anchoas, pescado, marisco", "Sulfitos", "Sí", "12-16 €", "Txakoli clásico, ligero, con aguja y muy fresco."],
    ["Itsasmendi", "Bodega Itsasmendi", "Bizkaiko Txakolina", "Blanco", "Hondarrabi Zuri", "Joven", 2023, 11.5, "7-9 ºC", "Pescado, marisco, pintxos", "Sulfitos", "Sí", "11-15 €", "Txakoli vizcaíno fresco y salino, perfecto de aperitivo."],

    # ===================== BLANCOS: Empordà =====================
    ["Perelada Blanc de Blancs", "Castillo Perelada", "Empordà", "Blanco", "Macabeo, Garnacha Blanca, Sauvignon Blanc", "Joven", 2023, 12.5, "8-10 ºC", "Pescado, marisco, arroces", "Sulfitos", "Sí", "7-10 €", "Blanco mediterráneo fresco y afrutado."],

    # ===================== BLANCOS/GENEROSOS: Jerez =====================
    ["Tío Pepe Fino", "González Byass", "Jerez", "Generoso", "Palomino Fino", "Crianza biológica (velo de flor)", "S/A", 15, "7-9 ºC", "Jamón, almendras, marisco, frituras de pescado", "Sulfitos", "Sí", "9-13 €", "Fino seco y punzante, criado bajo velo de flor. Aperitivo por excelencia."],
    ["La Gitana Manzanilla", "Bodegas Hidalgo", "Manzanilla-Sanlúcar de Barrameda", "Generoso", "Palomino Fino", "Crianza biológica (velo de flor)", "S/A", 15, "7-9 ºC", "Marisco, aceitunas, pescaíto frito", "Sulfitos", "Sí", "8-12 €", "Manzanilla seca y salina de Sanlúcar, ligera y muy gastronómica."],
    ["Tío Pepe Fino en Rama", "González Byass", "Jerez", "Generoso", "Palomino Fino", "Crianza biológica (en rama)", "S/A", 15, "7-9 ºC", "Jamón ibérico, quesos, marisco", "Sulfitos", "Sí", "14-19 €", "Fino sin clarificar ni filtrar, más intenso y complejo."],
]


def main():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Vinos"
    ws.append(CABECERA)
    for vino in VINOS:
        ws.append(vino)

    # Estilo de cabecera (granate vino)
    relleno = PatternFill(start_color="722F37", end_color="722F37", fill_type="solid")
    for celda in ws[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = relleno
        celda.alignment = Alignment(horizontal="center")

    anchos = [34, 28, 22, 12, 34, 28, 8, 11, 13, 42, 18, 8, 12, 60]
    for i, ancho in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(i)].width = ancho
    ws.freeze_panes = "A2"

    wb.save(ARCHIVO)
    print(f"Excel creado: {ARCHIVO.name} con {len(VINOS)} vinos.")


if __name__ == "__main__":
    main()
