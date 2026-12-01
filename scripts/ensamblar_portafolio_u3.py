"""Ensambla el portafolio de evidencias de Pentesting, Unidad 3.

El documento es acumulado (Parcial 1 + 2 + 3), igual que el de la Unidad 2:
se parte del portafolio de Unidad 2 ya compilado en el repositorio, se quita
su bloque de referencias, se agregan el separador del Parcial 3, las cuatro
tareas de la unidad, las evaluaciones finales del Parcial 3 y las referencias
consolidadas de todo el portafolio.

El indice (campo TOC) se escribe con sus entradas y numeros de pagina: WordCraft
no rellena el campo al convertir, asi que los numeros se toman de la PDF generada
y se repite la compilacion hasta que coincidan.

Uso:
    python scripts\\ensamblar_portafolio_u3.py [carpeta_de_salida]
"""

import copy
import os
import re
import shutil
import subprocess
import sys
import tempfile

import docx
import fitz
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor
from docxcompose.composer import Composer

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from ensamblar_portafolio import create_task_full_subdoc  # noqa: E402

REPO_DIR = os.path.abspath(os.path.join(HERE, '..'))
U2_BASE = os.path.join(REPO_DIR, 'portafolios', 'pentesting', 'unidad_2',
                       'Portafolio de evidencias Unidad 2_Carlos Eduardo Valencia.docx')
U3_SRC_DIR = os.path.join(REPO_DIR, 'portafolios', 'pentesting', 'unidad_3')
U3_OUT_NAME = 'Portafolio de evidencias Unidad 3_Carlos Eduardo Valencia'
MASTER_DIR = os.path.join(REPO_DIR, 'portafolios', 'pentesting', 'master')
MASTER_NAME = 'Portafolio_de_evidencias_Carlos_Eduardo_Valencia'
WORDCRAFT = r'C:\Program Files\WordCraft\wordcraft-cli.exe'

GUINDA = RGBColor(0x8B, 0x1E, 0x3F)

TAREAS_U3 = [
    (1, 'Reporte de utilización de THC-Hydra: auditoría de autenticación en línea',
     'Reporte_Utilizacion_Hydra_Carlos_Valencia.docx',
     'Reporte técnico de auditoría de contraseñas en línea con THC-Hydra sobre SSH y formularios HTTP-POST, '
     'con fase de reconocimiento, análisis comparativo de rendimiento y medidas de mitigación.'),
    (2, 'Ejercicio de explotación: Windows 7 (EternalBlue) y máquina Linux PwnLab',
     'Ejercicio_Explotacion_Windows7_PwnLab_Carlos_Valencia.docx',
     'Ejercicio de explotación controlada en dos escenarios: Windows 7 mediante EternalBlue (MS17-010) '
     'y la máquina Linux PwnLab (LFI hasta escalada de privilegios), con matriz de mitigación.'),
    (3, 'Informe sobre técnicas de elevación de privilegios',
     'Informe_Tecnicas_Elevacion_Privilegios_Carlos_Valencia.docx',
     'Informe técnico sobre elevación de privilegios en Linux y Windows, con su mapeo a MITRE ATT&CK (TA0004) '
     'y las herramientas automatizadas de auditoría.'),
    (4, 'Ensayo sobre acceso persistente en el pentesting ético',
     'Ensayo_Acceso_Persistente_Pentesting_Etico_Carlos_Valencia.docx',
     'Ensayo sobre técnicas de persistencia (MITRE ATT&CK TA0003), reglas de compromiso y el protocolo '
     'de limpieza post-explotación.'),
]

DIVISOR_U3 = ('Parcial 3', 'Unidad 3: Explotación y Post-Explotación')

EXPERIENCIA_U3 = (
    "En esta tercera unidad de Pentesting, centrada en la explotación y la post-explotación, pasé de analizar "
    "vulnerabilidades a comprobar su impacto en entornos controlados. Con THC-Hydra aprendí que la auditoría de "
    "contraseñas en línea depende tanto de la técnica como de la configuración del objetivo: comparé ataques de "
    "diccionario contra SSH y formularios HTTP-POST, y observé cómo los mecanismos de bloqueo y los límites de "
    "concurrencia cambian por completo el resultado. En los laboratorios de Windows 7 y PwnLab recorrí la cadena "
    "completa de explotación, desde el reconocimiento con Nmap NSE hasta la obtención de privilegios NT "
    "AUTHORITY\\SYSTEM y de root, lo que me permitió entender cómo una mala configuración pequeña puede "
    "comprometer un sistema entero. El estudio de la elevación de privilegios en Linux (binarios SUID, sudoers con "
    "NOPASSWD, tareas programadas) y en Windows (UAC, rutas de servicio sin comillas, tokens con "
    "SeImpersonatePrivilege) me dio un catálogo práctico para auditar y, sobre todo, para proponer mitigaciones "
    "concretas. Por último, el ensayo sobre persistencia me mostró que un ejercicio ético no termina con la "
    "explotación, sino con la limpieza verificada de cada mecanismo que dejé en el sistema."
)

COMENTARIOS_U3 = (
    "Esta unidad cambió la forma en que veo el papel del pentester. Ejecutar un exploit es la parte visible del "
    "trabajo; lo que realmente lo distingue es documentar cada paso, delimitar el alcance con Reglas de "
    "Compromiso, medir el impacto sin causar daños innecesarios y entregar al cliente un plan de remediación que "
    "pueda verificarse. Me quedo con la idea de que cada técnica ofensiva debe venir acompañada de su mitigación "
    "y de su prueba de limpieza. Agradezco la práctica guiada del docente, porque reproducir los ataques en el "
    "laboratorio me dio una comprensión que el texto por sí solo no habría dado."
)


def texto_de(elemento):
    return ''.join(t.text or '' for t in elemento.iter(qn('w:t')))


def encabezado(elemento, patron):
    """True si el elemento es un párrafo cuyo texto empieza con el patrón (sin distinguir mayúsculas)."""
    return elemento.tag == qn('w:p') and re.match(patron, texto_de(elemento).strip(), re.IGNORECASE) is not None


def normalizar(texto):
    return re.sub(r'\s+', ' ', texto).strip().lower()


def extraer_referencias(ruta, patron_encabezado):
    """Devuelve los párrafos que siguen al encabezado de referencias hasta el final del documento."""
    doc = docx.Document(ruta)
    refs, dentro = [], False
    for p in doc.paragraphs:
        texto = p.text.strip()
        if not texto:
            continue
        if re.match(patron_encabezado, texto, re.IGNORECASE):
            dentro = True
            continue
        if dentro:
            refs.append(texto)
    return refs


def copiar_evaluaciones_parcial2(body):
    """Copia el bloque de coevaluación y autoevaluación del Parcial 2, cambiándolo a Parcial 3."""
    elementos = list(body.iterchildren())
    ini = next(i for i, el in enumerate(elementos) if encabezado(el, r'Coevaluación final \(parcial 2\)'))
    fin = next(i for i, el in enumerate(elementos)
               if i > ini and encabezado(el, r'Experiencias de aprendizaje'))
    copia = [copy.deepcopy(el) for el in elementos[ini:fin]]
    for el in copia:
        for t in el.iter(qn('w:t')):
            if t.text and 'parcial 2' in t.text:
                t.text = t.text.replace('parcial 2', 'parcial 3')
    return copia


def quitar_referencias_parcial2(body):
    """Quita el bloque de referencias de la Unidad 2; las referencias se consolidan al final."""
    elementos = list(body.iterchildren())
    ini = next(i for i, el in enumerate(elementos)
               if encabezado(el, r'Referencias Bibliográficas Consolidadas'))
    for el in elementos[ini:]:
        if el.tag != qn('w:sectPr'):
            body.remove(el)


def crear_divisor(ruta_salida, parcial, nombre_unidad):
    """Hoja de presentación del parcial, con el mismo formato que la Unidad 2."""
    doc = docx.Document()
    sect = doc.sections[0]._sectPr
    sect.append(parse_xml(f'<w:vAlign {nsdecls("w")} w:val="center"/>'))
    p = doc.add_paragraph(style='Heading 1')
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(18)
    r1 = p.add_run(parcial + '\n')
    r1.font.name = 'Arial'
    r1.font.size = Pt(26)
    r1.font.bold = True
    r1.font.color.rgb = GUINDA
    r2 = p.add_run(nombre_unidad)
    r2.font.name = 'Arial'
    r2.font.size = Pt(18)
    r2.font.bold = True
    r2.font.color.rgb = GUINDA
    doc.save(ruta_salida)
    return ruta_salida


def agregar_texto_formal(doc, texto, tamano, negrita=False, justificado=False, espacio_despues=12):
    p = doc.add_paragraph()
    r = p.add_run(texto)
    r.font.name = 'Arial'
    r.font.size = Pt(tamano)
    r.font.bold = negrita
    if justificado:
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(espacio_despues)
    return p


def agregar_experiencias(doc):
    p = doc.add_paragraph(style='Heading 2')
    p.paragraph_format.page_break_before = True
    r = p.add_run('Experiencias de aprendizaje y comentarios finales (parcial 3)')
    r.font.name = 'Arial'
    r.font.size = Pt(16)
    r.font.bold = True
    r.font.color.rgb = GUINDA
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    agregar_texto_formal(doc, 'Experiencia de aprendizaje', 12, negrita=True, espacio_despues=4)
    agregar_texto_formal(doc, EXPERIENCIA_U3, 11, justificado=True, espacio_despues=12)
    agregar_texto_formal(doc, 'Comentarios finales', 12, negrita=True, espacio_despues=4)
    agregar_texto_formal(doc, COMENTARIOS_U3, 11, justificado=True, espacio_despues=16)


def agregar_referencias(doc, referencias):
    p = doc.add_paragraph(style='Heading 2')
    p.paragraph_format.page_break_before = True
    r = p.add_run('Referencias Bibliográficas Consolidadas (APA 7ª Edición)')
    r.font.name = 'Arial'
    r.font.size = Pt(16)
    r.font.bold = True
    r.font.color.rgb = GUINDA
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(12)
    for ref in referencias:
        pr = doc.add_paragraph(style='List Paragraph')
        rr = pr.add_run(ref)
        rr.font.name = 'Arial'
        rr.font.size = Pt(10)
        pr.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pr.paragraph_format.line_spacing = 1.15
        pr.paragraph_format.space_after = Pt(6)


def encabezados_del_documento(doc):
    """Lista (nivel, texto, parrafo) de los Heading 1 y 2, en orden, como los toma el indice."""
    lista = []
    for p in doc.paragraphs:
        nombre = p.style.name
        if nombre in ('Heading 1', 'Heading 2'):
            texto = p.text.split('\n')[0].strip()
            if texto:
                lista.append((1 if nombre == 'Heading 1' else 2, texto, p))
    return lista


def _run_xml(contenido):
    return parse_xml(f'<w:r {nsdecls("w")}>{contenido}</w:r>')


def _localizar_campo_toc(body):
    """Devuelve (primer_elemento, ultimo_elemento) del campo TOC existente, o None."""
    elementos = list(body.iterchildren())
    for i, el in enumerate(elementos):
        if el.tag != qn('w:p'):
            continue
        instr = ''.join(x.text or '' for x in el.iter(qn('w:instrText')))
        if 'TOC \\o' in instr:
            profundidad = 0
            for j in range(i, len(elementos)):
                for fc in elementos[j].iter(qn('w:fldChar')):
                    tipo = fc.get(qn('w:fldCharType'))
                    if tipo == 'begin':
                        profundidad += 1
                    elif tipo == 'end':
                        profundidad -= 1
                if profundidad == 0:
                    return el, elementos[j]
    return None


def escribir_indice(doc, encabezados, paginas):
    """Reemplaza el resultado del campo TOC por las entradas y sus numeros de pagina."""
    body = doc.element.body
    inicio_fin = _localizar_campo_toc(body)
    if inicio_fin is None:
        raise RuntimeError('No se encontro el campo TOC en el documento base.')
    inicio, fin = inicio_fin
    ancla = fin.getnext()
    elementos = list(body.iterchildren())
    i_ini, i_fin = elementos.index(inicio), elementos.index(fin)
    for el in elementos[i_ini:i_fin + 1]:
        body.remove(el)

    sec = doc.sections[0]
    ancho = sec.page_width - sec.left_margin - sec.right_margin
    nuevos = []
    for idx, (nivel, texto, _) in enumerate(encabezados):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.tab_stops.add_tab_stop(ancho, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        pf.space_after = Pt(3)
        if nivel == 2:
            pf.left_indent = Pt(16)
        if idx == 0:
            p._element.append(_run_xml('<w:fldChar w:fldCharType="begin"/>'))
            p._element.append(_run_xml('<w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText>'))
            p._element.append(_run_xml('<w:fldChar w:fldCharType="separate"/>'))
        r_texto = p.add_run(texto)
        r_texto.font.name = 'Arial'
        r_texto.font.size = Pt(10.5 if nivel == 1 else 10)
        r_texto.font.bold = nivel == 1
        r_pag = p.add_run('\t' + str(paginas[idx]))
        r_pag.font.name = 'Arial'
        r_pag.font.size = Pt(10.5 if nivel == 1 else 10)
        nuevos.append(p._element)
    cierre = doc.add_paragraph()
    cierre._element.append(_run_xml('<w:fldChar w:fldCharType="end"/>'))
    nuevos.append(cierre._element)
    for el in nuevos:
        ancla.addprevious(el)


def construir(ruta_salida, refs_final, paginas):
    """Arma el portafolio completo. Devuelve la lista de encabezados usada en el indice."""
    base = docx.Document(U2_BASE)
    body = base.element.body
    copia_eval_p3 = copiar_evaluaciones_parcial2(body)
    quitar_referencias_parcial2(body)

    carpeta = os.path.dirname(ruta_salida)
    divisor = crear_divisor(os.path.join(carpeta, '00_u3_divisor.docx'), *DIVISOR_U3)
    compositor = Composer(base)
    compositor.append(docx.Document(divisor))
    for num, titulo, archivo, instruccion in TAREAS_U3:
        ruta_sub = os.path.join(carpeta, f'tarea{num}_u3.docx')
        create_task_full_subdoc(os.path.join(U3_SRC_DIR, archivo), num, titulo, instruccion,
                                'Unidad 3 · Pentesting · Docente: Dr. Holzen A. Martínez García', ruta_sub)
        compositor.append(docx.Document(ruta_sub))

    sect = body.find(qn('w:sectPr'))
    for el in copia_eval_p3:
        sect.addprevious(el)
    agregar_experiencias(base)
    agregar_referencias(base, refs_final)

    encabezados = encabezados_del_documento(base)
    if paginas is None:
        paginas = [0] * len(encabezados)
    escribir_indice(base, encabezados, paginas)
    base.save(ruta_salida)
    return [(nivel, texto) for nivel, texto, _ in encabezados]


def convertir_pdf(docx_path, pdf_path):
    """Convierte con WordCraft sin --update-fields: ese modo vacia el indice."""
    res = subprocess.run([WORDCRAFT, 'convert', docx_path, pdf_path], capture_output=True, text=True)
    if res.returncode != 0 or not os.path.exists(pdf_path):
        raise RuntimeError(f'WordCraft fallo: {res.returncode} {res.stdout} {res.stderr}')


def paginas_desde_pdf(pdf_path, encabezados):
    """Pagina (1-based) donde aparece cada encabezado, buscando despues del indice."""
    pdf = fitz.open(pdf_path)
    textos = [normalizar(pg.get_text()) for pg in pdf]
    paginas_toc = [i for i, t in enumerate(textos[:8]) if re.search(r'\.{5,}', t)]
    inicio_cuerpo = max(paginas_toc) + 1 if paginas_toc else 1
    cursor = paginas_toc[0] if paginas_toc else 1
    resultado = []
    for idx, (_, texto) in enumerate(encabezados):
        clave = normalizar(texto)[:40]
        desde = cursor if idx == 0 else max(cursor, inicio_cuerpo)
        for j in range(desde, len(textos)):
            if clave in textos[j]:
                resultado.append(j + 1)
                cursor = j
                break
        else:
            raise RuntimeError(f'No se encontro el encabezado en la PDF: {texto}')
    return resultado


def main():
    salida = sys.argv[1] if len(sys.argv) > 1 else os.path.join(tempfile.gettempdir(), 'portafolio_u3')
    os.makedirs(salida, exist_ok=True)
    print('Carpeta de trabajo:', salida)

    refs = extraer_referencias(U2_BASE, r'Referencias Bibliográficas Consolidadas')
    for _, _, archivo, _ in TAREAS_U3:
        refs_tarea = extraer_referencias(os.path.join(U3_SRC_DIR, archivo), r'^(\d+\.\s*)?Referencias')
        print(f'  {archivo}: {len(refs_tarea)} referencias')
        refs += refs_tarea
    vistas, refs_final = set(), []
    for ref in refs:
        if ref.lower() not in vistas:
            vistas.add(ref.lower())
            refs_final.append(ref)
    refs_final.sort(key=lambda s: s.lower())
    print(f'Referencias consolidadas: {len(refs_final)}')

    final_docx = os.path.join(salida, U3_OUT_NAME + '.docx')
    final_pdf = os.path.join(salida, U3_OUT_NAME + '.pdf')
    paginas = None
    for pasada in range(1, 4):
        encabezados = construir(final_docx, refs_final, paginas)
        convertir_pdf(final_docx, final_pdf)
        nuevas = paginas_desde_pdf(final_pdf, encabezados)
        print(f'Pasada {pasada}: {len(encabezados)} entradas de indice.')
        if nuevas == paginas:
            break
        paginas = nuevas
    else:
        raise RuntimeError('El indice no converge tras 3 pasadas.')
    print('Indice estable. DOCX:', final_docx)
    print('PDF:', final_pdf)

    shutil.copy2(final_docx, os.path.join(U3_SRC_DIR, U3_OUT_NAME + '.docx'))
    shutil.copy2(final_pdf, os.path.join(U3_SRC_DIR, U3_OUT_NAME + '.pdf'))
    shutil.copy2(final_docx, os.path.join(MASTER_DIR, MASTER_NAME + '.docx'))
    shutil.copy2(final_pdf, os.path.join(MASTER_DIR, MASTER_NAME + '.pdf'))
    print('Copiado a unidad_3 y master.')


if __name__ == '__main__':
    main()
