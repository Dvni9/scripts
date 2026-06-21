import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ============================================================
# CONSTANTES DE ESTILO (PALETA DE COLORES PREMIUM)
# ============================================================
# Indigo / Violeta para títulos principales (#4F46E5)
COLOR_PRINCIPAL = RGBColor(79, 70, 229)
HEX_PRINCIPAL = "4F46E5"

# Cyan / Turquesa para subtítulos y énfasis secundarios (#06B6D4)
COLOR_SECUNDARIO = RGBColor(6, 182, 212)
HEX_SECUNDARIO = "06B6D4"

# Charcoal / Slate para el texto normal de lectura (#334155)
COLOR_TEXTO = RGBColor(51, 65, 85)
HEX_TEXTO = "334155"

# Gris claro para fondos y bordes (#F8FAFC y #E2E8F0)
HEX_FONDO_LIGERO = "F8FAFC"
HEX_BORDE = "E2E8F0"

# ============================================================
# FUNCIONES AUXILIARES XML PARA DISEÑO AVANZADO EN WORD
# ============================================================

def set_cell_background(cell, fill_hex):
    """Establece el color de fondo de una celda en Word."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)

def set_cell_margins(cell, top=140, bottom=140, left=180, right=180):
    """Aplica márgenes internos (padding) a una celda (en dxa: 20 dxa = 1 pt)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m_name, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        m = OxmlElement(f'w:{m_name}')
        m.set(qn('w:w'), str(val))
        m.set(qn('w:type'), 'dxa')
        tcMar.append(m)
    tcPr.append(tcMar)

def set_table_borders(table, color="CCCCCC", sz="4", val="single"):
    """Aplica bordes uniformes a toda la tabla."""
    tblPr = table._tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), val)
        border.set(qn('w:sz'), sz)
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), color)
        tblBorders.append(border)
    tblPr.append(tblBorders)

def make_callout_box(table, border_color="4F46E5", bg_color="F8FAFC"):
    """Convierte una tabla de 1x1 en un bloque de aviso destacado con borde lateral izquierdo grueso."""
    set_table_borders(table, val="none") # Borrar bordes por defecto
    
    cell = table.rows[0].cells[0]
    tcPr = cell._tc.get_or_add_tcPr()
    
    # Añadir borde izquierdo grueso
    tcBorders = OxmlElement('w:tcBorders')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '36') # ~4.5 pt
    left.set(qn('w:space'), '0')
    left.set(qn('w:color'), border_color)
    tcBorders.append(left)
    tcPr.append(tcBorders)
    
    # Fondo y márgenes
    set_cell_background(cell, bg_color)
    set_cell_margins(cell, top=160, bottom=160, left=240, right=160)

# ============================================================
# CONSTRUCCIÓN DEL DOCUMENTO
# ============================================================

def generar_manual():
    doc = Document()
    
    # 1. Configurar márgenes de página (2.5 cm / 1 pulgada en todos los lados)
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
        
    # 2. Configurar fuentes por defecto para el documento
    normal_style = doc.styles['Normal']
    normal_font = normal_style.font
    normal_font.name = 'Segoe UI'
    normal_font.size = Pt(11)
    normal_font.color.rgb = COLOR_TEXTO
    
    # ==========================================
    # PORTADA ESTILIZADA (Cabecera visual alta)
    # ==========================================
    
    # Espaciado superior inicial
    doc.add_paragraph().paragraph_format.space_before = Pt(40)
    
    p_pre = doc.add_paragraph()
    r_pre = p_pre.add_run("GUÍA OFICIAL DE USUARIO")
    r_pre.font.name = 'Segoe UI'
    r_pre.font.size = Pt(10)
    r_pre.font.bold = True
    r_pre.font.color.rgb = COLOR_SECUNDARIO
    p_pre.paragraph_format.space_after = Pt(6)
    
    p_titulo = doc.add_paragraph()
    r_titulo = p_titulo.add_run("Gestor de Invitaciones y Acceso QR")
    r_titulo.font.name = 'Segoe UI'
    r_titulo.font.size = Pt(28)
    r_titulo.font.bold = True
    r_titulo.font.color.rgb = COLOR_PRINCIPAL
    p_titulo.paragraph_format.space_after = Pt(12)
    
    p_sub = doc.add_paragraph()
    r_sub = p_sub.add_run("Control de acceso, envío masivo automatizado anti-spam e importación inteligente para Congresos y Eventos.")
    r_sub.font.name = 'Segoe UI'
    r_sub.font.size = Pt(13)
    r_sub.font.italic = True
    r_sub.font.color.rgb = COLOR_TEXTO
    p_sub.paragraph_format.space_after = Pt(200) # Espacio para empujar la meta-información
    
    # Línea divisoria
    p_divider = doc.add_paragraph()
    r_divider = p_divider.add_run("―" * 45)
    r_divider.font.color.rgb = COLOR_SECUNDARIO
    p_divider.paragraph_format.space_after = Pt(15)
    
    # Detalles de metadata en portada
    p_meta = doc.add_paragraph()
    r_meta = p_meta.add_run("Sociograph S.L.  |  Versión 1.1\n")
    r_meta.font.bold = True
    r_meta.font.color.rgb = COLOR_PRINCIPAL
    r_meta2 = p_meta.add_run("Documentación Técnica y Manual de Operaciones")
    r_meta2.font.size = Pt(10)
    
    doc.add_page_break()
    
    # ==========================================
    # ÍNDICE / SECCIONES
    # ==========================================
    
    def agregar_titulo_seccion(texto, nivel=1):
        """Agrega un encabezado estilizado con colores y espaciado consistente."""
        p = doc.add_paragraph()
        p.paragraph_format.keep_with_next = True
        
        if nivel == 1:
            p.paragraph_format.space_before = Pt(24)
            p.paragraph_format.space_after = Pt(8)
            run = p.add_run(texto)
            run.font.name = 'Segoe UI'
            run.font.size = Pt(18)
            run.font.bold = True
            run.font.color.rgb = COLOR_PRINCIPAL
            
            # Subrayado decorativo fino
            p_sub = doc.add_paragraph()
            r_sub = p_sub.add_run("―" * 15)
            r_sub.font.size = Pt(8)
            r_sub.font.color.rgb = COLOR_SECUNDARIO
            p_sub.paragraph_format.space_after = Pt(12)
            
        elif nivel == 2:
            p.paragraph_format.space_before = Pt(16)
            p.paragraph_format.space_after = Pt(6)
            run = p.add_run(texto)
            run.font.name = 'Segoe UI'
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = COLOR_SECUNDARIO
            
        elif nivel == 3:
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(texto)
            run.font.name = 'Segoe UI'
            run.font.size = Pt(11)
            run.font.bold = True
            run.font.color.rgb = COLOR_TEXTO
            
    def agregar_parrafo(texto, negrita_inicial="", cursiva=False, space_after=6):
        """Añade un párrafo normal con control fino del espaciado."""
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.15
        
        if negrita_inicial:
            run_b = p.add_run(negrita_inicial + " ")
            run_b.font.bold = True
            run_b.font.color.rgb = COLOR_TEXTO
            
        run = p.add_run(texto)
        run.font.italic = cursiva
        return p
        
    def agregar_item_lista(texto, negrita_prefijo=""):
        """Añade un elemento de lista viñeta con sangrado correcto."""
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        
        if negrita_prefijo:
            run_b = p.add_run(negrita_prefijo + " ")
            run_b.font.bold = True
            
        p.add_run(texto)
        return p

    def agregar_nota(texto, titulo="NOTA DE USO"):
        """Añade una caja de advertencia / llamada estilizada."""
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        make_callout_box(tbl, HEX_PRINCIPAL, HEX_FONDO_LIGERO)
        cell = tbl.rows[0].cells[0]
        
        # Escribir contenido en la celda
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(4)
        run_title = p.add_run(f"★ {titulo}\n")
        run_title.font.bold = True
        run_title.font.size = Pt(10.5)
        run_title.font.color.rgb = COLOR_PRINCIPAL
        
        run_body = p.add_run(texto)
        run_body.font.size = Pt(10)
        run_body.font.italic = True
        
        # Añadir un espacio después de la tabla en el flujo principal del doc
        p_space = doc.add_paragraph()
        p_space.paragraph_format.space_before = Pt(6)
        p_space.paragraph_format.space_after = Pt(6)

    # ==========================================
    # SECCIÓN 1: INTRODUCCIÓN Y ARQUITECTURA
    # ==========================================
    agregar_titulo_seccion("1. Introducción general")
    
    agregar_parrafo(
        "es una herramienta integrada de escritorio desarrollada en Python "
        "diseñada específicamente para automatizar la gestión de asistentes de congresos. Su propósito "
        "principal es la generación y distribución por correo electrónico de códigos QR únicos e individuales, "
        "y la validación instantánea del acceso físico mediante lectura de webcam en el evento.",
        negrita_inicial="El Gestor de Invitaciones QR"
    )
    
    agregar_parrafo(
        "El sistema interactúa con archivos locales planos (CSV) y hojas de cálculo (Excel), garantizando "
        "que el flujo de trabajo no dependa de complejas configuraciones de servidores externos de bases de datos."
    )
    
    agregar_titulo_seccion("Flujo de operaciones principal", nivel=2)
    agregar_item_lista("El administrador del evento inicia sesión mediante el protocolo seguro SMTP.", negrita_prefijo="1. Conexión SMTP:")
    agregar_item_lista("Se carga o importa el listado de asistentes desde un Excel o CSV al programa.", negrita_prefijo="2. Base de Datos:")
    agregar_item_lista("Se personaliza el asunto y el cuerpo del correo con invitaciones formales.", negrita_prefijo="3. Personalización:")
    agregar_item_lista("Se generan los códigos QR y se envían (manual o masivamente) de forma segura.", negrita_prefijo="4. Envío por Email:")
    agregar_item_lista("En el congreso, la webcam detecta los QR y registra la hora de ingreso del invitado.", negrita_prefijo="5. Control de Acceso:")

    # ==========================================
    # SECCIÓN 2: INICIO DE SESIÓN
    # ==========================================
    agregar_titulo_seccion("2. Conexión y Autenticación SMTP")
    
    agregar_parrafo(
        "Al ejecutar la aplicación, lo primero que se visualiza es una ventana modal de autenticación. "
        "El envío de los correos requiere la conexión a un servidor de salida de correo (SMTP) bajo el estándar TLS en el puerto 587."
    )
    
    agregar_titulo_seccion("Configuración mediante ini.xlsx", nivel=2)
    agregar_parrafo(
        "Para facilitar el trabajo con múltiples cuentas corporativas o comerciales, el programa lee automáticamente "
        "un archivo de Excel llamado ini.xlsx ubicado en la misma carpeta raíz que el programa. Este Excel debe estructurarse "
        "con las siguientes cabeceras en su primera fila:"
    )
    
    # Crear tabla de configuración de ini.xlsx
    tabla_ini = doc.add_table(rows=6, cols=3)
    tabla_ini.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tabla_ini, HEX_BORDE)
    
    headers = ["Columna en ini.xlsx", "Descripción / Valor", "Obligatorio"]
    for c_idx, h_text in enumerate(headers):
        cell = tabla_ini.rows[0].cells[c_idx]
        set_cell_background(cell, HEX_PRINCIPAL)
        set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
        p = cell.paragraphs[0]
        run = p.add_run(h_text)
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)
        run.font.size = Pt(10)
        
    filas_datos = [
        ("Nombre", "Nombre representativo que aparecerá en el desplegable de la app.", "Sí"),
        ("Correo / Email", "Dirección de correo electrónico desde la que se enviará la invitación.", "Sí"),
        ("Contraseña / Pass", "Contraseña del correo (o contraseña de aplicación si usas 2FA).", "Sí"),
        ("Servidor / Host", "Dirección SMTP (Ej. smtp.gmail.com). Si se deja vacío, autodetecta Gmail o Outlook.", "No"),
        ("Usuario / Login", "Nombre de usuario del servidor de correo. Si se omite, usa la dirección de correo.", "No")
    ]
    
    for r_idx, (col, desc, obl) in enumerate(filas_datos, start=1):
        row = tabla_ini.rows[r_idx]
        # Fondo alterno
        bg = HEX_FONDO_LIGERO if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, text in enumerate([col, desc, obl]):
            cell = row.cells[c_idx]
            set_cell_background(cell, bg)
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(text)
            run.font.size = Pt(9.5)
            if c_idx == 0:
                run.font.bold = True
            if c_idx == 2:
                run.font.italic = True
                
    doc.add_paragraph().paragraph_format.space_after = Pt(10) # espacio post tabla

    agregar_nota(
        "Si no existe el archivo 'ini.xlsx' o está mal configurado, la aplicación de manera automática "
        "conmutará a un formulario manual donde el administrador podrá introducir a mano la dirección de correo "
        "y la contraseña de manera directa.",
        titulo="MODO SIN INI.XLSX"
    )

    # ==========================================
    # SECCIÓN 3: BASE DE DATOS
    # ==========================================
    agregar_titulo_seccion("3. Gestión de la Base de Datos (Pestaña 1)")
    
    agregar_parrafo(
        "La primera pestaña del programa se encarga de mostrar la tabla interactiva de asistentes inscritos "
        "y permite importar masivamente nuevos contactos."
    )
    
    agregar_titulo_seccion("Importación inteligente de Excel / CSV", nivel=2)
    agregar_parrafo(
        "Al presionar el botón 'Importar Excel o CSV', se abre un explorador de archivos. El importador realiza "
        "un mapeo heurístico y dinámico para autodetectar las columnas sin importar su orden. Busca términos "
        "clave en las cabeceras (mayúsculas o minúsculas) tales como:"
    )
    agregar_item_lista("ID, N, Número, Numero", negrita_prefijo="• Número de Asistente:")
    agregar_item_lista("Nombre, Name", negrita_prefijo="• Nombre:")
    agregar_item_lista("Apellido, Apellidos, Surname, Last Name", negrita_prefijo="• Apellidos:")
    agregar_item_lista("Cargo, Puesto, Position, Role", negrita_prefijo="• Cargo:")
    agregar_item_lista("Empresa, Company, Compañía", negrita_prefijo="• Empresa:")
    agregar_item_lista("Correo, Email, Mail", negrita_prefijo="• Correo electrónico (Requerido):")
    
    agregar_parrafo(
        "Una vez mapeado, el programa formatea los datos y los guarda localmente en el archivo email.csv, "
        "el cual actúa como base de datos persistente de la aplicación."
    )
    
    agregar_nota(
        "Al hacer clic sobre cualquier asistente de la tabla visual, el sistema transferirá de forma automática "
        "todos sus datos personales a la pestaña 'Enviar Email' y te moverá de pestaña automáticamente para agilizar el envío manual.",
        titulo="ACCESO RÁPIDO DESDE LA TABLA"
    )

    # ==========================================
    # SECCIÓN 4: ENVÍO DE EMAILS
    # ==========================================
    doc.add_page_break()
    agregar_titulo_seccion("4. Personalización y Envío de Emails (Pestaña 2)")
    
    agregar_parrafo(
        "En esta pestaña se gestiona la comunicación directa con el asistente. Contiene dos secciones bien definidas: "
        "el formulario del invitado y el personalizador de textos de envío."
    )
    
    agregar_titulo_seccion("Personalización de Plantillas", nivel=2)
    agregar_parrafo(
        "Puedes modificar libremente el 'Asunto' y el 'Cuerpo central' del correo directamente en la interfaz. "
        "Esta información se guarda de forma persistente y específica para cada usuario SMTP en el archivo plantilla_email.json "
        "para que no tengas que reescribirlo al volver a iniciar la aplicación."
    )
    
    agregar_titulo_seccion("La Estructura Especial Anti-Spam", nivel=2)
    agregar_parrafo(
        "Para garantizar que los correos electrónicos no sean rechazados por los proveedores de correo o redirigidos a la carpeta "
        "de spam, la aplicación utiliza una arquitectura avanzada de composición de mensajes:"
    )
    agregar_item_lista(
        "Se inyectan las cabeceras estándar obligatorias en internet: Date (Fecha de envío) y Message-ID (un ID único de transacción "
        "basado en tu dominio). Sin estas cabeceras, servicios como Gmail marcan el correo como no verificado y fraudulento.",
        negrita_prefijo="• Cabeceras de legitimidad:"
    )
    agregar_item_lista(
        "El mensaje se empaqueta en una jerarquía MIME. Contiene un cuerpo alternativo en texto plano y otro estructurado en HTML. "
        "El HTML utiliza un diseño corporativo estilizado con degradados, bordes redondeados y una caja destacada para el QR.",
        negrita_prefijo="• Cuerpo Dual (MIME):"
    )
    agregar_item_lista(
        "El código QR generado (un hash seguro SHA-256 único de 15 caracteres) no se adjunta de forma tradicional, sino que "
        "se incrusta de forma inline utilizando un Content-ID (CID). Esto hace que el QR aparezca visualmente integrado en la plantilla "
        "del cuerpo del correo, reduciendo drásticamente el score de peligrosidad de los filtros de spam.",
        negrita_prefijo="• Incrustación Inline (CID):"
    )
    agregar_item_lista(
        "Durante el 'Envío Masivo', el programa introduce una pausa obligatoria de 1.5 segundos entre correos. "
        "Esto evita que el servidor SMTP de origen se sature y bloquee tu cuenta por ráfagas sospechosas (Burst Sending).",
        negrita_prefijo="• Retraso controlado (Throttling):"
    )

    # ==========================================
    # SECCIÓN 5: ESCÁNER Y CONTROL
    # ==========================================
    agregar_titulo_seccion("5. Escáner y Control de Acceso (Pestaña 3)")
    
    agregar_parrafo(
        "El día del congreso, este módulo se activa en los terminales de acceso para la validación de acreditaciones."
    )
    
    agregar_titulo_seccion("Funcionamiento del Lector QR", nivel=2)
    agregar_item_lista(
        "Presiona el botón 'Iniciar Cámara'. Se encenderá la webcam por defecto (ID 0) y mostrará el flujo de vídeo "
        "en la ventana de la aplicación.",
        negrita_prefijo="1. Captura de vídeo:"
    )
    agregar_item_lista(
        "Al presentar un QR impreso o en el móvil ante la cámara, el motor de OpenCV detecta sus contornos, dibuja un "
        "recuadro verde alrededor y extrae el hash del asistente.",
        negrita_prefijo="2. Detección y feedback visual:"
    )
    agregar_item_lista(
        "El sistema valida el código QR comparándolo con el listado principal de 'email.csv'. Si coincide, busca el número, "
        "nombre, apellidos e institución del asistente y lo muestra en pantalla.",
        negrita_prefijo="3. Validación instantánea:"
    )
    agregar_item_lista(
        "La asistencia se registra automáticamente agregando una fila al archivo 'response.csv' con la información "
        "del asistente y la marca de tiempo de su acceso, evitando registros duplicados.",
        negrita_prefijo="4. Registro en response.csv:"
    )
    agregar_item_lista(
        "Tras leer un QR con éxito, el escáner se pausa temporalmente durante 2.5 segundos. Esto evita que la misma tarjeta "
        "se escanee repetidamente por accidente al retirarla del campo de visión.",
        negrita_prefijo="5. Intervalo de gracia (Cooldown):"
    )

    # ==========================================
    # SECCIÓN 6: RESOLUCIÓN DE PROBLEMAS
    # ==========================================
    doc.add_page_break()
    agregar_titulo_seccion("6. Resolución de Problemas Frecuentes")
    
    agregar_parrafo(
        "A continuación, se listan los problemas comunes de configuración y operación con sus respectivas soluciones:"
    )
    
    # Tabla de resolución de problemas
    tabla_resolucion = doc.add_table(rows=5, cols=2)
    tabla_resolucion.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tabla_resolucion, HEX_BORDE)
    
    # Ancho de columnas de la tabla
    tabla_resolucion.columns[0].width = Inches(2.2)
    tabla_resolucion.columns[1].width = Inches(4.3)
    
    # Cabecera de la tabla
    headers_res = ["Síntoma / Problema", "Solución Recomendada"]
    for c_idx, h_text in enumerate(headers_res):
        cell = tabla_resolucion.rows[0].cells[c_idx]
        set_cell_background(cell, HEX_PRINCIPAL)
        set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
        p = cell.paragraphs[0]
        run = p.add_run(h_text)
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)
        run.font.size = Pt(10)
        
    problemas = [
        ("Error de autenticación al conectar (SMTPAuthenticationError)", 
         "1. Verifica que el correo y contraseña en 'ini.xlsx' sean correctos.\n"
         "2. Si usas Gmail u Outlook con verificación en dos pasos (2FA), debes crear una 'Contraseña de aplicación' desde la configuración de seguridad de tu cuenta de Google/Microsoft, y usar esa clave de 16 letras en lugar de tu clave habitual."),
        
        ("Los correos de prueba siguen entrando en la carpeta de Spam", 
         "1. Asegúrate de probar el envío con un Asunto y un Cuerpo realistas. Los filtros heurísticos catalogan inmediatamente como spam correos que solo dicen 'test', 'prueba' o palabras inconexas.\n"
         "2. Envía un correo de prueba a un servicio como Mail-Tester para verificar si tu IP o dominio de envío está en alguna lista negra global."),
        
        ("No se detecta la cámara al hacer clic en 'Iniciar Cámara'", 
         "1. Asegúrate de que ninguna otra aplicación (como Zoom, Teams, Skype) esté usando la webcam en segundo plano.\n"
         "2. Si utilizas una webcam externa USB, desconéctala y conéctala en otro puerto USB y vuelve a intentarlo."),
        
        ("El importador indica que no encuentra la columna de correo", 
         "Asegúrate de que la hoja de Excel o CSV tenga una primera fila con cabeceras de columna claras. El importador busca el término 'correo', 'email' o 'mail'. Si la columna se llama de forma totalmente distinta (ej. 'Destinatario'), cámbiala a 'Correo' en tu archivo de origen.")
    ]
    
    for r_idx, (sintoma, solucion) in enumerate(problemas, start=1):
        row = tabla_resolucion.rows[r_idx]
        bg = HEX_FONDO_LIGERO if r_idx % 2 == 1 else "FFFFFF"
        
        # Celda síntoma
        cell_s = row.cells[0]
        set_cell_background(cell_s, bg)
        set_cell_margins(cell_s, top=100, bottom=100, left=120, right=120)
        p_s = cell_s.paragraphs[0]
        p_s.paragraph_format.space_after = Pt(2)
        run_s = p_s.add_run(sintoma)
        run_s.font.bold = True
        run_s.font.size = Pt(9.5)
        
        # Celda solución
        cell_sol = row.cells[1]
        set_cell_background(cell_sol, bg)
        set_cell_margins(cell_sol, top=100, bottom=100, left=120, right=120)
        p_sol = cell_sol.paragraphs[0]
        p_sol.paragraph_format.space_after = Pt(2)
        run_sol = p_sol.add_run(solucion)
        run_sol.font.size = Pt(9.5)

    doc.add_paragraph().paragraph_format.space_after = Pt(20)

    # ============================================================
    # GUARDAR DOCUMENTO
    # ============================================================
    ruta_salida = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Manual_Usuario_Gestor_Invitaciones.docx")
    doc.save(ruta_salida)
    print(f"Manual generado con éxito en: {ruta_salida}")

if __name__ == "__main__":
    generar_manual()
