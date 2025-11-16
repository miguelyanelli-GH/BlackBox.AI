from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Contenido del Punto 1
punto_1_contenido = """1. FUNDAMENTACIÓN

El presente Diseño Curricular de la Tecnicatura Superior en Desarrollo de Software se fundamenta en la necesidad de formar profesionales capacitados para responder a las demandas del sector productivo y tecnológico actual. La transformación digital y la creciente dependencia de sistemas informáticos en todos los ámbitos de la sociedad requieren técnicos superiores con sólida formación en desarrollo de software.

Esta carrera busca formar profesionales con competencias técnicas y habilidades blandas que les permitan desempeñarse eficientemente en equipos de desarrollo, aplicando metodologías ágiles, buenas prácticas de programación y principios de ingeniería de software. El diseño curricular contempla una formación integral que combina conocimientos teóricos con práctica profesionalizante, preparando a los estudiantes para insertarse rápidamente en el mercado laboral.

La propuesta formativa se alinea con los lineamientos de la Ley de Educación Superior N° 24.521 y responde a las necesidades del contexto socioeconómico regional y nacional, promoviendo el desarrollo de competencias que permitan a los egresados adaptarse a los constantes cambios tecnológicos del sector."""

# Contenido del Punto 1.1
punto_1_1_contenido = """1.1. MARCO NORMATIVO Y CONTEXTO INSTITUCIONAL

El presente diseño curricular se enmarca en la normativa vigente para la Educación Superior en Argentina, específicamente:

- Ley de Educación Nacional N° 26.206
- Ley de Educación Superior N° 24.521
- Resoluciones del Consejo Federal de Educación sobre Educación Técnico Profesional
- Normativas jurisdiccionales específicas para Institutos de Educación Superior

La institución que dicta esta carrera se compromete a garantizar:
- Infraestructura tecnológica adecuada (laboratorios de informática, conectividad, software)
- Cuerpo docente calificado con formación específica en las áreas de desarrollo de software
- Vinculación con el sector productivo mediante convenios y prácticas profesionalizantes
- Actualización permanente de contenidos según evolución tecnológica

El contexto institucional favorece la formación de técnicos superiores mediante la articulación entre teoría y práctica, promoviendo espacios de aprendizaje colaborativo y proyectos reales que simulan situaciones del ámbito laboral."""

# Contenido del Punto 1.2
punto_1_2_contenido = """1.2. PERFIL PROFESIONAL Y ALCANCES DEL TÍTULO

El egresado de la Tecnicatura Superior en Desarrollo de Software será un profesional capacitado para:

COMPETENCIAS TÉCNICAS:
- Analizar, diseñar, desarrollar, implementar y mantener sistemas de software
- Aplicar metodologías de desarrollo ágiles y tradicionales
- Programar en múltiples lenguajes y paradigmas de programación
- Diseñar y administrar bases de datos
- Desarrollar aplicaciones web, móviles y de escritorio
- Implementar pruebas de software y asegurar la calidad del producto
- Trabajar con sistemas de control de versiones y herramientas de colaboración

COMPETENCIAS PROFESIONALES:
- Trabajar en equipos multidisciplinarios
- Comunicarse efectivamente con usuarios y stakeholders
- Gestionar proyectos de desarrollo de software
- Resolver problemas de manera creativa y eficiente
- Actualizarse permanentemente en nuevas tecnologías

ALCANCES DEL TÍTULO:
El Técnico Superior en Desarrollo de Software está habilitado para:
- Participar en todas las etapas del ciclo de vida del desarrollo de software
- Desarrollar aplicaciones informáticas en diversos entornos y plataformas
- Realizar mantenimiento correctivo, adaptativo y evolutivo de sistemas
- Asesorar en la selección de tecnologías y herramientas de desarrollo
- Capacitar usuarios en el uso de sistemas desarrollados
- Desempeñarse en empresas de tecnología, organismos públicos, como freelance o emprendedor tecnológico"""

def crear_documento_word(titulo, contenido, nombre_archivo):
    """Crea un documento Word con el contenido especificado"""
    doc = Document()
    
    # Agregar título
    titulo_doc = doc.add_heading(titulo, 0)
    titulo_doc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Agregar espacio
    doc.add_paragraph()
    
    # Agregar contenido
    parrafos = contenido.strip().split('\n\n')
    for parrafo in parrafos:
        p = doc.add_paragraph(parrafo.strip())
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        # Configurar formato
        for run in p.runs:
            run.font.size = Pt(12)
            run.font.name = 'Arial'
    
    # Guardar documento
    doc.save(nombre_archivo)
    print(f"✓ Archivo creado: {nombre_archivo}")

# Crear los tres documentos
crear_documento_word(
    "PUNTO 1: FUNDAMENTACIÓN",
    punto_1_contenido,
    "/vercel/sandbox/Punto_1_Fundamentacion.docx"
)

crear_documento_word(
    "PUNTO 1.1: MARCO NORMATIVO Y CONTEXTO INSTITUCIONAL",
    punto_1_1_contenido,
    "/vercel/sandbox/Punto_1.1_Marco_Normativo.docx"
)

crear_documento_word(
    "PUNTO 1.2: PERFIL PROFESIONAL Y ALCANCES DEL TÍTULO",
    punto_1_2_contenido,
    "/vercel/sandbox/Punto_1.2_Perfil_Profesional.docx"
)

print("\n✓ Todos los archivos Word han sido creados exitosamente")
