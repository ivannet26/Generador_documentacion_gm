# Configuración central: variables de entorno, rutas y constantes.

import os
import sys
from pathlib import Path
from dotenv import load_dotenv

BASE_DIR = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent.parent))
if not getattr(sys, 'frozen', False):
    BASE_DIR = Path(__file__).resolve().parent.parent

load_dotenv(BASE_DIR / '.env')
load_dotenv()
ARCHIVOS_DIR = BASE_DIR / "archivos"
PLANTILLAS_DIR = ARCHIVOS_DIR / "plantillas"
PLANT_CERT_DIR = PLANTILLAS_DIR / "certificados"
PLANT_CONST_DIR = PLANTILLAS_DIR / "constancias"

# Flask
SECRET_KEY = os.getenv("FLASK_SECRET_KEY")

# Google Sheets
SHEETS_CSV_URL = os.getenv("SHEETS_CSV_URL", "")

# MySQL (Aiven)
MYSQL_HOST = os.getenv("MYSQL_HOST")
MYSQL_USER = os.getenv("MYSQL_USER")
MYSQL_PASSWORD = os.getenv("MYSQL_PASSWORD") or os.getenv("DB_PASSWORD")
MYSQL_DB = os.getenv("MYSQL_DB")
MYSQL_DB_GM = os.getenv("MYSQL_DB_GM", "gmingenieros")
MYSQL_PORT = int(os.getenv("MYSQL_PORT", "3306"))

ALLOWED_TEMPLATE_EXT = {".docx"}

ACTIVIDADES_POR_CARRERA = {
    "INGENIERÍA CIVIL": (
        "● Elaboración de expedientes individuales con fines de tasación y diagnósticos técnicos legales.\n"
        "● Elaboración de memorias descriptivas, tasaciones.\n"
        "● Desarrollo de plano de viviendas, distribución, afectación, ubicación, perimétricos, entre otros.\n"
        "● Elaboración de certificados de búsqueda catastral, análisis técnico legal de predios afectados.\n"
        "● Elaboración de valorizaciones, estudios de mercado para viviendas, obras complementarias, cultivos, terrenos, entre otros.\n"
        "● Elaboración de mapas temáticos, conversión de archivos en formatos DWG, KMZ a SHP.\n"
        "● Recopilación y análisis de datos espaciales, imágenes raster, superposición de shapefiles, elaboración de planos clave, entre otros."
    ),
    "ARQUITECTURA": (
        "● Elaboración de expedientes individuales con fines de tasación y diagnósticos técnicos legales.\n"
        "● Elaboración de memorias descriptivas, tasaciones.\n"
        "● Desarrollo de plano de viviendas, distribución, afectación, ubicación, perimétricos, entre otros.\n"
        "● Elaboración de certificados de búsqueda catastral, análisis técnico legal de predios afectados.\n"
        "● Elaboración de valorizaciones, estudios de mercado para viviendas, obras complementarias, cultivos, terrenos, entre otros.\n"
        "● Elaboración de mapas temáticos, conversión de archivos en formatos DWG, KMZ a SHP.\n"
        "● Recopilación y análisis de datos espaciales, imágenes raster, superposición de shapefiles, elaboración de planos clave, entre otros."
    ),
    "INGENIERÍA GEOGRÁFICA": (
        "● Desarrollo de líneas base físicas, ambientales y biológicas\n"
        "● Análisis de base de datos alfanuméricos\n"
        "● Elaboración de mapas temáticos, conversión de archivos en formatos DWG, KMZ a SHP.\n"
        "● Recopilación y análisis de datos espaciales, imágenes raster, superposición de shapefiles, elaboración de planos clave, entre otros."
    ),
    "DISEÑO DE INTERIORES": (
        "● Elaboración de expedientes individuales con fines de tasación y diagnósticos técnicos legales.\n"
        "● Elaboración de memorias descriptivas, tasaciones.\n"
        "● Desarrollo de plano de viviendas, distribución, afectación, ubicación, perimétricos, entre otros.\n"
        "● Elaboración de certificados de búsqueda catastral, análisis técnico legal de predios afectados.\n"
        "● Elaboración de valorizaciones, estudios de mercado para viviendas, obras complementarias, cultivos, terrenos, entre otros.\n"
        "● Elaboración de mapas temáticos, conversión de archivos en formatos DWG, KMZ a SHP.\n"
        "● Recopilación y análisis de datos espaciales, imágenes raster, superposición de shapefiles, elaboración de planos clave, entre otros."
    ),
    "INGENIERÍA AMBIENTAL": (
        "● Elaboración de instrumentos de gestión ambiental.\n"
        "● Descripción de línea base física, biológica.\n"
        "● Levantamiento de observaciones y coordinaciones con la entidad.\n"
        "● Elaboración de matrices de impactos y planes de manejo ambiental.\n"
        "● Estudios de monitoreo ambiental (aire, agua, ruido, suelo) así como de monitoreos ocupacionales."
    ),
    "BIÓLOGO": (
        "● Elaboración de líneas base biológica\n"
        "● Descripción de flora y fauna presente en áreas de influencia para estudios ambientales\n"
        "● Participación en elaboración de instrumentos de gestión ambiental, referente al componente biológico\n"
        "● Desarrollo de monitoreos biológicos\n"
        "● Elaboración planes de muestreo biológicos"
    ),
    "SOCIÓLOGOANTROPÓLOGO": (
        "● Elaboración de líneas base social\n"
        "● Desarrollo de talleres y reuniones informativas generales\n"
        "● Elaboración de encuestas, toma de datos socioeconómicos entre otros\n"
        "● Análisis y elaboración de cuadros y gráficos estadísitcos e interpretación de los mismos\n"
        "● Elaboración de programas de ayuda social a poblaciones vulnerables"
    ),
    "INGENIERÍA AGRONOMÍAFORESTAL": (
        "● Elaboración de expedientes individuales con fines de tasación y diagnósticos técnicos legales.\n"
        "● Elaboración de memorias descriptivas, tasaciones.\n"
        "● Desarrollo de plano de viviendas, distribución, afectación, ubicación, perimétricos, entre otros.\n"
        "● Tasaciones de cultivos, árboles, obras complementarias y viviendas\n"
        "● Elaboración de memorias descriptivas y planos para expedientes individuales"
    ),
    "ADMINISTRACIÓN": (
        "● Elaboración y seguimientos de control del personal\n"
        "● Cálculo de pagos y liquidaciones a trabajadores\n"
        "● Evaluación de personal, entrevistas de trabajo, selección del personal\n"
        "● Envío de cartas y cotizaciones a clientes\n"
        "● Seguimiento de propuestas económicas, facturas en trámite\n"
        "● Apoyo en búsqueda de nuevos proyectos en la OSCE, armado de licitaciones y propuestas\n"
        "● Organización de archivos de trabajo, manuales operativos, documentación\n"
        "● Apoyo en el área técnicas para revisión de expedientes, fichas socioeconómicas, fichas técnicas de campo, revisión de documentos e informes entre otros.\n"
        "● Apoyo en la cotización de logística de campo, cronogramas, seguimiento de fechas de entregables, entre otros.\n"
        "● Asistencia en la gerencias"
    ),
    "DERECHO": (
        "● Análisis de partidas registrales, títulos archivados.\n"
        "● Revisión de expedientes técnicos legales, condición jurídica de afectados.\n"
        "● Elaboración de diagnósticos técnicos legales.\n"
        "● Análisis de predios en base al Decreto Legislativos N° 1192 y sus modificatorias.\n"
        "● Recopilación de documentación legal, constancias de posesión, partidas registrales, declaraciones juradas de colindantes.\n"
        "● Cuadro resumen de afectados, condición jurídica, entre otros.\n"
        "● Envío de cartas de solicitud de información registral y bases gráficas a entidades públicas y privadas."
    ),
    "MARKETING Y PUBLICIDAD": (
        "● Elaboración de banners, afiches\n"
        "● Manejo de redes sociales de la empresa (Facebook, Instagram, entre otros)\n"
        "● Ideas y propuestas de negocios para captar clientes en sector industria, transporte, minería e hidrocarburos, entre otros.\n"
        "● Obtención de base de datos de empresas a fin de contactarlos y captar potenciales clientes\n"
        "● Elaboración de brochure actualizado de la empresa, experiencia de la empresa, otros.\n"
        "● Asistencia en la gerencia\n"
        "● Seguimiento a clientes, inscripción y registro a entidades para elaboración de estudios ambientales\n"
        "● Posicionamiento de la marca a otros rubros\n"
        "● Comunity manager para redes sociales\n"
        "● Armado y elaboración de expedientes de licitación"
    )
}

MAP_CARRERAS = {
    "ARQUITECTURA Y URBANISMO": 1, "DERECHO": 2, "DIBUJANTE TECNICO MECANICO": 3,
    "ING. INDUSTRIAL": 4, "ING. CIVIL": 5, "ADMINISTRACIÓN Y MARKETING": 6,
    "ARQUITECTURA Y DISEÑO DE INT.": 7, "INGENIERÍA DE SISTEMAS": 8,
    "ADMINISTRACION Y NEGOCIOS INTERNACIONALES": 9, "ADMINISTRACION DE EMPRESAS": 10,
    "ECONÓMIA Y NEGOCIOS INTERNACIONALES": 11, "INGENIERIA DE SOFTWARE": 12,
    "DISEÑO Y DESARROLLO DE MAQUINAS": 13, "DISEÑO Y ADMINISTRACIÓN BANCARIA Y FINANCIERA": 14,
    "INGENIERÍA AMBIENTAL": 15, "INGENIERIA GEOLOGICA": 16, "INGENIERÍA EN GESTIÓN AMBIENTAL": 17,
    "PSICOLOGIA": 18, "INGENIERIA GEOGRÀFICA": 19, "DISEÑO GRAFICO": 20,
    "ING. EN SEGURIDAD LABORAL Y AMBIENTAL": 21, "INGENIERÍA COMERCIAL": 22,
    "INGENIERÍA BIOTECNOLÓGICA": 23, "INGENIERÍA AGRÍCOLA": 24, "SOCIOLOGIA": 25,
    "INGENIERÍA DE CIBERSEGURIDAD": 26, "SIN DEFINIR..": 27, "ARQUITECTURA": 28,
    "INGENIERA INDUSTRIAL Y DE SISTEMAS": 29, "INGENIERÍA DE SISTEMAS DE  INFORMACION": 30,
    "ADMINISTRACIÓN": 31, "PUBLICIDAD Y MULTIMEDIA": 33, "ADMINISTRACIÓN HOTELERA Y TURISMO": 34,
    "INGENIERIA DE GESTION EMPRESARIAL": 35, "CONTABILIDAD": 36, "ARQUITECTURA Y DISEÑO": 37,
    "ADMINISTRACION DE HOTELES Y TURISMO": 38, "DESARROLLO DE SOFTWARE": 51,
    "INGENIERIA MECANICA": 53, "INGENIERÍA DE MINAS": 55, "GEOGRAFÍA Y MEDIO AMBIENTE": 56,
    "BIOINGENIERIA": 57, "BIOLOGÍA": 58
}

MAP_INSTITUCIONES = {
    "SIN DEFINIR": 1, "UNIVERSIDAD PRIVADA DEL NORTE": 2, "SENATI": 3,
    "UNIVERSIDAD CESAR VALLEJO": 4, "UNIVERSIDAD PERUANA DE CIENCIAS APLICADAS": 5,
    "UNIVERSIDAD DE LIMA": 6, "UNIVERSISAD SAN MARTIN DE PORRES": 7,
    "UNIVERSIDAD SAN MARTIN DE PORRES": 7,
    "UNIVERSIDAD NACIONAL DE SAN CRISTOBAL DE HUAMANGA": 8, "UNIVERSIDAD NACIONAL DE CAJAMARCA": 9,
    "UNIVERSIDAD CATÓLICA SAN PABLO": 10, "UNIVERSIDAD DE PIURA": 11,
    "UNIVERSIDAD NACIONAL MAYOR DE SAN MARCOS": 12, "UNIVERSIDAD NACIONAL DE INGENIERIA": 13,
    "UNIVERSIDAD RICARDO PALMA": 14, "UNIVERSIDAD CATOLICA SANTO TORIBIO DE MOGROVEJO": 15,
    "UNIVERSIDAD NACIONAL DE SAN AGUSTÍN DE AREQUIPA": 16, "UNIVERSIDAD CATÓLICA LOS ÁNGELES DE CHIMBOTE": 17,
    "UNIVERSIDAD PRIVADA ANTENOR ORREGO": 19, "UNIVERSIDAD AUTÓNOMA DEL PERÚ": 20,
    "UNIVERSIDAD NACIONAL DE MOQUEGUA": 21, "UNIVERSIDAD CATOLICA DE SANTA MARIA": 22,
    "UNIVERSIDAD NACIONAL DE SAN ANTONIO ABAD DEL CUSCO": 23, "UNIVERSIDAD CONTINENTAL": 24,
    "UNIVERSIDAD TECNOLOGICA DEL PERU": 25, "IDAT": 26,
    "UNIVERSIDAD NACIONAL FEDERICO VILLAREAL (UNFV)": 27, "UNIVERSIDAD NACIONAL TECNOLÓGICA DE LIMA SUR": 29,
    "UNIVERSIDAD NACIONAL DE SAN MARTÍN": 30, "UNIVERSIDAD SAN IGNACIO DE LOYOLA": 31,
    "UNIVERSIDAD FEMENINA DEL SAGRADO CORAZÓN (UNIFE)": 32, "PONTIFICIA UNIVERSIDAD CATÓLICA DEL PERÚ": 33,
    "UNIVERSIDAD NACIONAL DE PIURA": 34, "UNIVERSIDAD CIENTÍFICA DEL SUR": 35,
    "UNIVERSIDAD NACIONAL PEDRO RUIZ GALLO": 36, "UNIVERSIDAD DE INGENIERÍA Y TECNOLOGÍA (UTEC)": 37,
    "UNIVERSIDAD PRIVADA SAN JUAN BAUTISTA": 38, "UNIVERSIDAD NACIONAL DEL CALLAO": 39,
    "UNIVERSIDAD NACIONAL AGRARIA LA MOLINA": 40, "UNIVERSIDAD NACIONAL DE FRONTERA": 41,
    "UNIVERSIDAD DE CIENCIAS Y ARTES DE AMÉRICA LATINA (UCAL)": 42, "ESCUELA DE ADMINISTRACIÓN DE NEGOCIOS PARA GRADUADOS (ESAN)": 43,
    "UNIVERSIDAD ANDINA DEL CUSCO": 44, "UNIVERSIDAD TECNOLOGICA DE LOS ANDES": 45,
    "INSTITUTO DE EDUCACIÓN SUPERIOR PRIVADO ZEGEL": 46, "UNIVERSIDAD NACIONAL JOSÉ FAUSTINO SÁNCHEZ CARRIÓN (UNJFSC)": 47,
    "UNIVERSIDAD PERUANA UNIÓN": 49, "UNIVERSIDAD CATOLICA SEDES SAPIENTIAE (UCSS)": 50,
    "UNIVERSIDAD DEL PACÍFICO": 51, "UNIVERSIDAD NACIONAL DE EDUCACIÓN ENRIQUE GUZMÁN Y VALLE": 52,
    "UNIVERSIDAD NACIONAL SANTIAGO ANTÚNEZ DE MAYOLO": 53, "UNIVERSIDAD NACIONAL INTERCULTURAL DE LA SELVA CENTRAL JUAN SANTOS ATAHUALPA": 54,
    "UNIVERSIDAD NACIONAL DE LA AMAZONIA PERUANA": 55, "UNIVERSIDAD NACIONAL INTERCULTURAL DE LA AMAZONIA": 56,
    "TOULOUSE LAUTREC": 57, "UNIVERSIDAD NACIONAL DE BARRANCA": 58,
    "UNIVERSIDAD NACIONAL DE TRUJILLO": 59, "UNIVERSIDAD NACIONAL DE UCAYALI": 60,
    "UNIVERSIDAD NACIONAL DEL SANTA": 65, "COLEGIO INGENIERÍA SAC": 66,
    "I.E.P. SANTA ROSA": 67, "ACADEMIA PRE-U": 68, "CENTRO DE IDIOMAS AMERICANO": 72,
    "I.E.P. ADVENTISTA": 73, "INSTITUTO TECNOLÓGICO SUR": 74, "UNIVERSIDAD DE HUANUCO": 102
}

MAP_FACULTADES = {
    "POR DEFINIR...": 1, "INGENIERÍA": 2, "DERECHO": 3, "CIENCIAS CONTABLES": 4,
    "ADMINISTRACIÓN": 5, "DISEÑO": 6, "LICENCIATURA": 7, "ARQUITECTURA": 8,
    "INGENIERÍA Y ARQUITECTURA": 9, "CIENCIAS ECONÓMICAS Y ADMINISTRATIVA": 10,
    "INGENIERÍA CIVIL": 11, "INGENERÍA CIVIL Y ARQUITECTURA": 12, "ARQUITECTURA URBANISMO Y ARTES": 13,
    "INGENIERÍA DE SISTEMAS E INFORMÁTICA": 14, "CIENCIAS SOCIALES": 15, "CIENCIAS E INGENIERÍA": 16,
    "INGENIERIA AMBIENTAL": 17, "CIENCIAS EMPRESARIALES": 18, "ARQUITECTURA E INGENIERIA": 19,
    "ARQUITECTURA Y DISEÑO": 20, "ING. GEOLÓGICA, MINERA, METALÚRGICA Y GEOGRÁFICA": 22,
    "FACULTAD DE PROCESOS": 23, "FACULTAD DE LETRAS Y CIENCIAS HUMANAS": 26,
    "INGENIERIA QUIMICA": 27, "NEGOCIOS": 28
}

