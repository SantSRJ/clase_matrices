from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# Crear presentación
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

# Definir colores
COLOR_PRINCIPAL = RGBColor(102, 126, 234)  # Azul
COLOR_SECUNDARIO = RGBColor(118, 75, 162)  # Púrpura
COLOR_FACIL = RGBColor(40, 167, 69)  # Verde
COLOR_MEDIO = RGBColor(255, 193, 7)  # Amarillo
COLOR_DIFICIL = RGBColor(220, 53, 69)  # Rojo
COLOR_DIOS = RGBColor(139, 0, 139)  # Púrpura oscuro

# Ejercicios
ejercicios = [
    # NIVEL FÁCIL (1-10)
    {
        "numero": 1,
        "titulo": "Crear Matriz Simple",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "Crea una matriz 2×2 con los números 1, 2, 3, 4",
        "solucion": "matriz = [[1, 2], [3, 4]]"
    },
    {
        "numero": 2,
        "titulo": "Acceso a Elemento",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "¿Cuál es el valor de matriz[0][1] en [[5, 6], [7, 8]]?",
        "solucion": "Respuesta: 6\nmatriz[0][1] accede a fila 0, columna 1"
    },
    {
        "numero": 3,
        "titulo": "Número de Filas",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "¿Cuántas filas tiene la matriz [[1,2,3],[4,5,6],[7,8,9]]?",
        "solucion": "Respuesta: 3 filas\nlen(matriz) devuelve 3"
    },
    {
        "numero": 4,
        "titulo": "Obtener Fila Completa",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "Extrae la segunda fila de [[1,2,3],[4,5,6],[7,8,9]]",
        "solucion": "fila = matriz[1]\nResultado: [4, 5, 6]"
    },
    {
        "numero": 5,
        "titulo": "Modificar Elemento",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "Cambia el valor matriz[0][0] a 100 en [[1,2],[3,4]]",
        "solucion": "matriz[0][0] = 100\nmatriz ahora es [[100,2],[3,4]]"
    },
    {
        "numero": 6,
        "titulo": "Crear Matriz con Rango",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "Crea una matriz 3×3 con números del 1 al 9",
        "solucion": "matriz = [[1,2,3],[4,5,6],[7,8,9]]"
    },
    {
        "numero": 7,
        "titulo": "Suma de Una Fila",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "Suma los elementos de la fila [10, 20, 30]",
        "solucion": "suma = sum([10, 20, 30])\nResultado: 60"
    },
    {
        "numero": 8,
        "titulo": "Primer y Último Elemento",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "Obtén el primer y último elemento de [[1,2,3],[4,5,6]]",
        "solucion": "primero = matriz[0][0]  # 1\nultimo = matriz[1][2]  # 6"
    },
    {
        "numero": 9,
        "titulo": "Matriz Rectangular",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "Crea una matriz 2×4 con números del 1 al 8",
        "solucion": "matriz = [[1,2,3,4],[5,6,7,8]]"
    },
    {
        "numero": 10,
        "titulo": "Dimensiones Totales",
        "nivel": "Fácil",
        "color": COLOR_FACIL,
        "consigna": "¿Cuántos elementos totales hay en una matriz 3×5?",
        "solucion": "Total = 3 × 5 = 15 elementos"
    },
    
    # NIVEL MEDIO (11-25)
    {
        "numero": 11,
        "titulo": "Recorrer Matriz con Bucles",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Recorre e imprime todos los elementos de una matriz 2×3",
        "solucion": "for i in range(len(matriz)):\n    for j in range(len(matriz[i])):\n        print(matriz[i][j])"
    },
    {
        "numero": 12,
        "titulo": "Suma Total",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Calcula la suma de todos los elementos de [[1,2,3],[4,5,6]]",
        "solucion": "suma = 0\nfor fila in matriz:\n    suma += sum(fila)\nResultado: 21"
    },
    {
        "numero": 13,
        "titulo": "Extraer Columna",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Extrae la columna 1 de [[1,2,3],[4,5,6],[7,8,9]]",
        "solucion": "columna = [fila[1] for fila in matriz]\nResultado: [2, 5, 8]"
    },
    {
        "numero": 14,
        "titulo": "Matriz de Ceros",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Crea una matriz 4×4 llena de ceros",
        "solucion": "matriz = [[0 for _ in range(4)] for _ in range(4)]"
    },
    {
        "numero": 15,
        "titulo": "Matriz de Unos",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Crea una matriz 3×3 llena de unos",
        "solucion": "matriz = [[1 for _ in range(3)] for _ in range(3)]"
    },
    {
        "numero": 16,
        "titulo": "Suma de Columna",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Calcula la suma de la columna 0 de [[10,20],[30,40],[50,60]]",
        "solucion": "suma = sum(fila[0] for fila in matriz)\nResultado: 90"
    },
    {
        "numero": 17,
        "titulo": "Promedio de Fila",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Calcula el promedio de [10, 20, 30]",
        "solucion": "promedio = sum([10,20,30]) / len([10,20,30])\nResultado: 20"
    },
    {
        "numero": 18,
        "titulo": "Elemento Mayor",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Encuentra el elemento mayor en [[1,9,3],[4,5,6],[7,2,8]]",
        "solucion": "maximo = max(max(fila) for fila in matriz)\nResultado: 9"
    },
    {
        "numero": 19,
        "titulo": "Matriz Diagonal",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Crea una matriz 4×4 con 1s en la diagonal y 0s en el resto",
        "solucion": "matriz = [[1 if i==j else 0 for j in range(4)] for i in range(4)]"
    },
    {
        "numero": 20,
        "titulo": "Contar Elementos",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Cuenta cuántos 5s hay en [[1,5,3],[5,5,6],[7,5,8]]",
        "solucion": "contador = sum(fila.count(5) for fila in matriz)\nResultado: 4"
    },
    {
        "numero": 21,
        "titulo": "Reemplazar Valores",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Reemplaza todos los valores > 5 por 0 en [[1,6,3],[4,8,6]]",
        "solucion": "for i in range(len(m)):\n    for j in range(len(m[i])):\n        if m[i][j] > 5: m[i][j] = 0"
    },
    {
        "numero": 22,
        "titulo": "Matriz Inversa Manual",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Crea una copia de [[1,2,3],[4,5,6]]",
        "solucion": "copia = [fila[:] for fila in matriz]"
    },
    {
        "numero": 23,
        "titulo": "Comparar Matrices",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "¿Son iguales [[1,2],[3,4]] y [[1,2],[3,4]]?",
        "solucion": "iguales = matriz1 == matriz2\nResultado: True"
    },
    {
        "numero": 24,
        "titulo": "Matriz Aleatoria",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Crea una matriz 3×3 con números aleatorios del 1 al 10",
        "solucion": "import random\nmatriz = [[random.randint(1,10) for _ in range(3)] for _ in range(3)]"
    },
    {
        "numero": 25,
        "titulo": "Suma por Filas",
        "nivel": "Medio",
        "color": COLOR_MEDIO,
        "consigna": "Calcula la suma de cada fila en [[1,2,3],[4,5,6],[7,8,9]]",
        "solucion": "sumas = [sum(fila) for fila in matriz]\nResultado: [6, 15, 24]"
    },
    
    # NIVEL DIFÍCIL (26-39)
    {
        "numero": 26,
        "titulo": "Matriz Transpuesta",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Calcula la transpuesta de [[1,2,3],[4,5,6]]",
        "solucion": "trans = [[matriz[i][j] for i in range(len(matriz))] for j in range(len(matriz[0]))]"
    },
    {
        "numero": 27,
        "titulo": "Multiplicación Matriz-Vector",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Multiplica [[1,2],[3,4]] × [5,6] para obtener [17, 39]",
        "solucion": "resultado = [sum(matriz[i][j]*vector[j] for j in range(len(vector))) for i in range(len(matriz))]"
    },
    {
        "numero": 28,
        "titulo": "Multiplicación de Matrices",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Multiplica dos matrices 2×2",
        "solucion": "resultado = [[sum(m1[i][k]*m2[k][j] for k in range(len(m2))) for j in range(len(m2[0]))] for i in range(len(m1))]"
    },
    {
        "numero": 29,
        "titulo": "Determinante 2×2",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Calcula el determinante de [[a,b],[c,d]]",
        "solucion": "det = matriz[0][0]*matriz[1][1] - matriz[0][1]*matriz[1][0]"
    },
    {
        "numero": 30,
        "titulo": "Huella (Trace)",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Calcula la suma de la diagonal de [[1,2,3],[4,5,6],[7,8,9]]",
        "solucion": "traza = sum(matriz[i][i] for i in range(len(matriz)))\nResultado: 15"
    },
    {
        "numero": 31,
        "titulo": "Rotación 90°",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Rota una matriz 90° en sentido horario",
        "solucion": "rotada = [[matriz[len(matriz)-1-j][i] for j in range(len(matriz))] for i in range(len(matriz[0]))]"
    },
    {
        "numero": 32,
        "titulo": "Reflejo Horizontal",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Refleja una matriz horizontalmente",
        "solucion": "reflejada = [fila[::-1] for fila in matriz]"
    },
    {
        "numero": 33,
        "titulo": "Reflejo Vertical",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Refleja una matriz verticalmente",
        "solucion": "reflejada = matriz[::-1]"
    },
    {
        "numero": 34,
        "titulo": "Búsqueda en Matriz",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Encuentra la posición [i,j] del valor 5 en [[1,2,3],[4,5,6]]",
        "solucion": "for i in range(len(m)):\n    for j in range(len(m[i])):\n        if m[i][j] == 5: return (i, j)"
    },
    {
        "numero": 35,
        "titulo": "Submatriz",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Extrae la submatriz de filas 0-1 y columnas 0-1 de una 3×3",
        "solucion": "submatriz = [matriz[i][:2] for i in range(2)]"
    },
    {
        "numero": 36,
        "titulo": "Suma de Diagonales",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Suma las dos diagonales de [[1,2,3],[4,5,6],[7,8,9]]",
        "solucion": "d1 = sum(matriz[i][i] for i in range(len(matriz)))\nd2 = sum(matriz[i][len(matriz)-1-i] for i in range(len(matriz)))\ntotal = d1 + d2 - matriz[1][1]"
    },
    {
        "numero": 37,
        "titulo": "Inversa de Matriz 2×2",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Calcula la inversa de [[a,b],[c,d]]",
        "solucion": "det = m[0][0]*m[1][1] - m[0][1]*m[1][0]\ninversa = [[m[1][1]/det, -m[0][1]/det], [-m[1][0]/det, m[0][0]/det]]"
    },
    {
        "numero": 38,
        "titulo": "Matriz Simétrica",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Verifica si una matriz es simétrica",
        "solucion": "es_simetrica = all(matriz[i][j] == matriz[j][i] for i in range(len(matriz)) for j in range(len(matriz)))"
    },
    {
        "numero": 39,
        "titulo": "Rango de Matriz",
        "nivel": "Difícil",
        "color": COLOR_DIFICIL,
        "consigna": "Calcula el rango (rank) de una matriz 3×3 usando Gauss",
        "solucion": "from numpy.linalg import matrix_rank\nrango = matrix_rank(matriz)"
    },
    
    # NIVEL DIOS (40)
    {
        "numero": 40,
        "titulo": "NIVEL DIOS: Eigenvectores y Eigenvalores",
        "nivel": "NIVEL DIOS",
        "color": COLOR_DIOS,
        "consigna": "Calcula los eigenvalores y eigenvectores de una matriz 3×3 siguiendo el proceso de diagonalización. Resuelve det(A-λI)=0 y luego encuentra los espacios nulos correspondientes. Implementa manualmente o usando NumPy/SciPy.",
        "solucion": "import numpy as np\nfrom numpy.linalg import eig\neigenvalores, eigenvectores = eig(matriz)\nprint('Eigenvalores:', eigenvalores)\nprint('Eigenvectores:\\n', eigenvectores)\n\n# O manualmente:\n# 1. Construir A - λI\n# 2. Calcular det(A - λI) = 0\n# 3. Resolver la ecuación característica\n# 4. Para cada λ, resolver (A - λI)v = 0\n# 5. Normalizar vectores"
    }
]

def agregar_diapositiva_titulo(prs, titulo, subtitulo):
    """Agrega una diapositiva de título"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = COLOR_PRINCIPAL
    
    # Título
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = titulo
    title_frame.paragraphs[0].font.size = Pt(54)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Subtítulo
    subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = subtitulo
    subtitle_frame.paragraphs[0].font.size = Pt(28)
    subtitle_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    subtitle_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

def agregar_diapositiva_ejercicio(prs, ejercicio):
    """Agrega una diapositiva de ejercicio"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 245, 245)
    
    # Encabezado con color según dificultad
    header = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1.2))
    header.fill.solid()
    header.fill.fore_color.rgb = ejercicio["color"]
    header.line.color.rgb = ejercicio["color"]
    
    # Número y título
    header_text = header.text_frame
    header_text.text = f"Ejercicio {ejercicio['numero']}: {ejercicio['titulo']}"
    header_text.paragraphs[0].font.size = Pt(28)
    header_text.paragraphs[0].font.bold = True
    header_text.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    header_text.paragraphs[0].alignment = PP_ALIGN.CENTER
    header_text.vertical_anchor = 1  # Centrado vertical
    
    # Badge de nivel
    nivel_badge = slide.shapes.add_textbox(Inches(8.5), Inches(0.35), Inches(1.3), Inches(0.5))
    nivel_frame = nivel_badge.text_frame
    nivel_frame.text = ejercicio["nivel"]
    nivel_frame.paragraphs[0].font.size = Pt(12)
    nivel_frame.paragraphs[0].font.bold = True
    nivel_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    nivel_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Consigna
    consigna_title = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(0.4))
    consigna_title_frame = consigna_title.text_frame
    consigna_title_frame.text = "📝 CONSIGNA:"
    consigna_title_frame.paragraphs[0].font.size = Pt(16)
    consigna_title_frame.paragraphs[0].font.bold = True
    consigna_title_frame.paragraphs[0].font.color.rgb = COLOR_PRINCIPAL
    
    consigna_box = slide.shapes.add_textbox(Inches(0.7), Inches(2), Inches(8.6), Inches(1.5))
    consigna_frame = consigna_box.text_frame
    consigna_frame.word_wrap = True
    consigna_frame.text = ejercicio["consigna"]
    consigna_frame.paragraphs[0].font.size = Pt(14)
    consigna_frame.paragraphs[0].font.color.rgb = RGBColor(50, 50, 50)
    
    # Línea divisoria
    line = slide.shapes.add_shape(1, Inches(0.5), Inches(3.7), Inches(9), Inches(0))
    line.line.color.rgb = RGBColor(200, 200, 200)
    line.line.width = Pt(2)
    
    # Solución
    solucion_title = slide.shapes.add_textbox(Inches(0.5), Inches(3.9), Inches(9), Inches(0.4))
    solucion_title_frame = solucion_title.text_frame
    solucion_title_frame.text = "✅ SOLUCIÓN:"
    solucion_title_frame.paragraphs[0].font.size = Pt(16)
    solucion_title_frame.paragraphs[0].font.bold = True
    solucion_title_frame.paragraphs[0].font.color.rgb = RGBColor(40, 167, 69)
    
    solucion_box = slide.shapes.add_textbox(Inches(0.7), Inches(4.4), Inches(8.6), Inches(2.8))
    solucion_frame = solucion_box.text_frame
    solucion_frame.word_wrap = True
    solucion_frame.text = ejercicio["solucion"]
    solucion_frame.paragraphs[0].font.size = Pt(12)
    solucion_frame.paragraphs[0].font.color.rgb = RGBColor(0, 0, 0)
    solucion_frame.paragraphs[0].font.name = 'Courier New'
    
    # Número de página
    page_num = slide.shapes.add_textbox(Inches(9.3), Inches(7.1), Inches(0.5), Inches(0.3))
    page_frame = page_num.text_frame
    page_frame.text = f"{ejercicio['numero']}"
    page_frame.paragraphs[0].font.size = Pt(10)
    page_frame.paragraphs[0].font.color.rgb = RGBColor(150, 150, 150)

# Agregar diapositiva de título
agregar_diapositiva_titulo(prs, "🎓 MATRICES EN PYTHON", "40 Ejercicios de Fácil a NIVEL DIOS")

# Agregar diapositivas de dificultad
agregar_diapositiva_titulo(prs, "NIVEL FÁCIL", "Ejercicios 1-10: Conceptos Básicos")

for ej in ejercicios[:10]:
    agregar_diapositiva_ejercicio(prs, ej)

agregar_diapositiva_titulo(prs, "NIVEL MEDIO", "Ejercicios 11-25: Operaciones con Bucles")

for ej in ejercicios[10:25]:
    agregar_diapositiva_ejercicio(prs, ej)

agregar_diapositiva_titulo(prs, "NIVEL DIFÍCIL", "Ejercicios 26-39: Álgebra Lineal")

for ej in ejercicios[25:39]:
    agregar_diapositiva_ejercicio(prs, ej)

# Agregar diapositiva especial para NIVEL DIOS
agregar_diapositiva_ejercicio(prs, ejercicios[39])

# Agregar diapositiva final
slide_final = prs.slides.add_slide(prs.slide_layouts[6])
background = slide_final.background
fill = background.fill
fill.solid()
fill.fore_color.rgb = COLOR_DIOS

final_text = slide_final.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(3))
final_frame = final_text.text_frame
final_frame.word_wrap = True
final_frame.text = "🏆 ¡FELICIDADES!\n\nHas completado los 40 ejercicios de matrices.\n\n¡Eres ahora un MAESTRO de matrices en Python!"
for paragraph in final_frame.paragraphs:
    paragraph.font.size = Pt(36)
    paragraph.font.bold = True
    paragraph.font.color.rgb = RGBColor(255, 255, 255)
    paragraph.alignment = PP_ALIGN.CENTER

# Guardar presentación
prs.save('Matrices_Python_40_Ejercicios.pptx')
print("✅ Presentación creada exitosamente: 'Matrices_Python_40_Ejercicios.pptx'")
