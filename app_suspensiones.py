"""
================================================================================
SISTEMA DE GESTIÓN DE SUSPENSIONES ESCOLARES
Institución Educativa Tomás Carrasquilla — Medellín
================================================================================
Uso:  python -m streamlit run app_suspensiones.py
================================================================================
"""

import io
import json
import zipfile
from datetime import date, timedelta
from pathlib import Path

import streamlit as st
from docxtpl import DocxTemplate

# ── Persistencia ─────────────────────────────────────────────────────────────
HISTORIAL_FILE = Path(__file__).parent / "suspensiones_historial.json"

def cargar_historial() -> list:
    try:
        if HISTORIAL_FILE.exists():
            with open(HISTORIAL_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return []

def guardar_historial(registros: list):
    try:
        with open(HISTORIAL_FILE, "w", encoding="utf-8") as f:
            json.dump(registros, f, ensure_ascii=False, indent=2)
    except Exception as e:
        st.warning(f"No se pudo guardar el historial: {e}")

# ── Session state ─────────────────────────────────────────────────────────────
if "registros"  not in st.session_state: st.session_state.registros  = cargar_historial()
if "faltas_sel" not in st.session_state: st.session_state.faltas_sel = []
if "form_key"   not in st.session_state: st.session_state.form_key   = 0

# ══════════════════════════════════════════════════════════════════════════════
# DATOS INSTITUCIONALES
# ══════════════════════════════════════════════════════════════════════════════
ESTUDIANTES = {
    "0°": ["ALVAREZ MORA EMILIANO","ALVARINO PEREZ JOSHUA DAVID","ARBOLEDA SANCHEZ EMILIA","ARISTIZABAL JARAMILLO VIOLETTA","BATIZTA VELASQUEZ RONALDO","BEDOYA DURAN MARIA CAMILA","BERMUDEZ MARTINEZ ORIANA","CALDERON ZAPATA MATIAS","CARDONA CADAVID LUCIANA","CHALA CUESTA ANUARD","CHICA JARABA THOMAS","DURANGO QUINTERO JUAN FELIPE","FERNANDEZ HENAO EMILIA","GARCIA GRACIANO ANGELINA","GUEVARA CHAIVEZ GAEL ANDRES","HENAO ALVARINO DAYLING SOFIA","LOAIZA BARRERA ANDY","MALDONADO LOPEZ MIGUEL ANGEL","MARRUFO RINCON SANTIAGO","MARTINEZ VARGAS JESSIE VALENTINA","MEDRANO MENDOZA LIAM","MONSALVE TORO MATIAS","NEGRETE HINCAPIE ANTONELLA","ORTIZ RINCON ANTONELLA","PALMA CUESTA MARIANGEL","RESTREPO PRESIGA ESTEBAN","RUEDA LONDOÑO JESUS DAVID","SALAZAR FORERO MARTINA","SIMANCA MORELO ARTURO","VALENCIA CASTAÑO ISAAC","ZAPATA PEREZ JUAN JOSE"],
    "1°": ["ALVAREZ GOMEZ EFRAN DE JESUS","ARGAEZ GARCIA GABRIELA","ARIAS GARCIA EMMANUEL","BETANCUR LUISI VALERIE VALESKA","BRAVO GOMEZ DYLAN LUIS ERNESTO","CASTILLO MENDOZA EMILIANO","CASTRO GONZALEZ NICOLAS","CORREA FRANCO EMMANUEL","CUERVO LOPEZ EMMA","DIAZ PERALTA LIANA","GALEANO LARGO NICOLAS","GOMEZ AGUDELO MARTINA","GUERRERO MEDINA JUAN SEBASTIAN","IZQUIER RODRIGUEZ MOISES DE JESUS","JIMENEZ VERGARA JHOEL","LENIS PARRA ISAAC","LEON NUÑEZ SANTIAGO","MARRUFO RINCON LYAN EMMANUEL","MEDRANO MENDOZA EMMA","MENDOZA CALLES DELSY SOFIA","MORENO QUEVEDO SHARA","OCHOA GARCIA ANGEL ISAIAS","OSORIO AGUDELO MARIA ANGEL","PEREZ DIAZ SEBASTIAN ABRAHAN","QUINTERO SEPULVEDA JEREMIAS","QUINTERO SEPULVEDA JOSUE","QUIÑONEZ RODRIGUEZ ANGEL BENJAMIN","RIOS ARCILA ALEJANDRO","ROJAS LOAIZA THIAGO","SANCHEZ SANCHEZ VALERI","SUESCUN JARAMILLO MATIAS","TUBERQUIA SALDARRIAGA SEBASTIAN","URIBE JIMENEZ YULIAN ANDRES","VALENCIA SERNA LIAM DAVID","VANEGAS NAVAS SUSANA","VARGAS URBINA LYAM ISAI","VASCO RODAS JACOBO","VASQUEZ VELEZ ITZAN","ZAPATA AVENDAÑO MARIA ALENADRA"],
    "2°": ["ALARCON CASTRILLON JOEL","ALARCON CASTRILLON JUANA","ALVAREZ AMAYA EMILIANO","ALVIS MEZA VALERY SOFIA","ARIAS CARRASQUILLA ANTONIA","ARIAS PINO THIAGO","ATEHORTUA VASQUEZ LIAM","BETANCUR TABORDA SANTIAGO","BLANCO RAMOS MARIA JOSE","BOLIVAR QUINTERO EMMANUEL","BUITRAGO ALEMAN EMILIANO","CHAVARRO CANO MARIO SAID","ESPINOZA RODRIGUEZ MOISES EDUARDO","FERNANDEZ HENAO LUISA FERNANDA","GARCES MEJIA SAMANTHA","GOMEZ BOLIVAR SAMARA","GONZALEZ LOPEZ MARIA ANTONIA","ISAZA MOLINA ISAAC","JARABA RAMIREZ EMILY","JUNCO HERRERA LUCIANA","LENIS PARRA MATIAS","LEON ORDOÑEZ LIAM MARTIN","MARIN SALDARRIAGA ERICK","MONSALVE MARTINEZ EMILIO","MORA GIRALDO MARIA PAULA","MUÑOZ CARDONA LUCIANA","OCAMPO TORO EMMANUEL","OLIVEROS SANCHEZ THIAGO","OROZCO POLENTINO DOMINYK MATIAS","ORTIZ AGUIRRE DYLAN","PARDO GALVIS EMANUEL","PATIÑO LOPEZ VIOLETA","PEREA LOPEZ ISABELLA","PINO TAMAYO ANTHONY","SANCHEZ PADRON ALANAH SALOME","SOTO GOMEZ MAXIMILIANO","TABORDA MORALES HAILY YISETH","TAFUR CARDONA JERONIMO","TOVAR LARA ALANA SINAÍ","VASQUEZ GARCIA VALLOLETH","VERGARA GAVIRIA EMILIA"],
    "3°": ["ALVAREZ GOMEZ EFRAIYOLITH ESTHES","ARRIETA GARCES EMILIANO","BERNAL TORREGLOSA ISABELLA","BOLIVAR QUINTERO EMILIANO","CANO DIAZ MARIA ISABEL","CARDONA VELEZ MARIANGEL","CHAVARRIA GIRALDO MATIAS","DE LA OSSA LONDOÑO LUCIANA","DURANGO QUINTERO JUAN ESTEBAN","ESTRADA GIRALDO HEIDY YISETH","GALEANO LARREA MATIAS","GAVIRIA AMAYA SAMANTHA","GIL LONDOÑO CRISTOPHER","GOMEZ RAMIREZ EMILIANO","GONZALEZ VELASQUEZ MATIAS JOSE","GUEVARA CHAIVEZ GABRIEL ALESSANDRO","HERNANDEZ CALLEJAS JULIETA","HERNANDEZ CALLEJAS MARIANA","LENIS GOMEZ SUSANA","LOPEZ PERDOMO IAN FELIPE","MARTINEZ RAVELO MARIA JOSE","MARTINEZ ZAMORA LUCIANA","MEJIA MIRA EMILIANO","MELO RODRIGUEZ CHRISTOPERH SMITH","MIRANDA CARDONA SAMANTA","MONTOYA SIERRA SANTIAGO","MORENO MORALES BENJAMIN","MURIEL MORALES ISAAC","OJEDA DIAZ KHLOE DAYAM","OLIVEROS ALZATE MARIANGEL","POSADA CONTRERAS MAXIMILIANO","RAMIREZ SUAREZ ANA SOFIA","ROA MEJIA FREDDY JHOAN","SIERRA ARRIOLA LUCIANA","SILVA DIAZ AARON MATHIAS","TOBON CONTRERAS SALOME","TORRES FERNANDEZ NEHEMIAS SAMUEL","VALLEJO MARTINEZ EMMANUEL","VASQUEZ ACOSTA ISAAC GABRIEL","VELASQUEZ MANCO SALOME","ZAPATA CAÑOLA LUCIANA","ZAPATA PEREZ JUAN ANDRES"],
    "4°": ["ALVAREZ GOMEZ EVANSHELY SOFIA","ARDILA ESCOBAR MARIA ISABELLA","BETANCUR JIMENEZ SAMANTHA","BETANCUR MARIN MARIANGEL","BLANDON HINESTROZA BREYS MIGUEL","CALDERON POSADA ALAN","CALIMEÑO PALACIOS YAILER SMITH","CARDONA LUNA JACOBO","CASTRO MORA ARIAN","CUADROS ARBOLEDA JHON MATIAS","DORRONSORO MUÑOZ LIA SAMARA","DUQUE CASTAÑO EMMANUEL","DUQUE LONDOÑO EMILIANO","ESCOBAR PEREZ SAMANTHA","FERNANDEZ HENAO MAXIMILIANO","GARAVITO ACOSTA SANDY CELESTE","GIRALDO VALENCIA MARIA ANTONIA","GUISAO RESTREPO JUAN PABLO","HERNANDEZ VALENCIA MAXIMILIANO","ISAZA MOLINA MAXIMILIANO","JIMENEZ AGUDELO JUAN JOSE","JUNCO HERRERA BENJAMIN","LENIS PARRA JOSE MIGUEL","LOAIZA BARRERA NICOLAS","MEJIA SIERRA MATHIAS","MESA LOPEZ SAMUEL ARKANGEL","MIRA ALVAREZ RENATA","NEGRETE HINCAPIE EMILY","PUERTA CALLE SANTIAGO","RAMIREZ ANGEL PAULINA","RESTREPO RODRIGUEZ FRANCO","RODRIGUEZ PALACIO LUISA FERNANDA","SALDARRIAGA HENAO MARIANGEL","SANCHEZ SANCHEZ DANIELA","SERNA GUERRA EVELYN VICTORIA","SUAREZ RODIÑO ISABELLA","TAMAYO OQUENDO MARIA JOSÉ","TORO GIRALDO JERONIMO","TRUJILLO VARELAS JERONIMO","TUBERQUIA URANGO MARTIN","VANEGAS MURILLO SOFIA","VASQUEZ PEÑA DAVID","VEGA POLO NICOLE","VILLA PEINADO JESUS DAVID"],
    "5°": ["ACOSTA SERPA YURANY","AGUDELO MORENO MAXIMILIANO","ARANGO MESA SOFIA","ARBELAEZ BALCAZAR JOHAN MAURICIO","BARCO MONSALVE EMMANUEL","BEDOYA PULGARIN DAVID","BERNAL TORREGLOSA SALOME","BOLIVAR DE ARCO AARON SEBASTHIAN","CAMPIÑO MARTINEZ JERONIMO","CARDONA AGUIRRE EMILY","CARDONA BRITTO MERIAN NICOLE","CAYAMA GUERRERO DAYMAR","CORREA FRANCO MARIA BELEN","CORREA RIOS MARIA CELESTE","CUARTAS MEJIA GUADALUPE","DE LA OSSA LONDOÑO VALERIA","DUQUE AGUDELO MATIAS","GAVIRIA PATERNINA SOFIA","GONZALEZ MARQUEZ MAXIMILIANO","HOLGUIN BEDOYA EMMANUEL","LANCE CESPEDES JUAN SEBASTIAN","LOPEZ PERDOMO JAVIER SEBASTIAN","MONSALVE BEDOYA JERONIMO","MONTOYA SIERRA MARIA ALEJANDRA","MUÑOZ OSPINA THALIANA","PEÑA RODRIGUEZ ANDRES EDUARDO","PICO USME MIGUEL ANGEL","QUINTERO ACOSTA MARIA ISABEL","RAMIREZ GOMEZ SAMUEL","RESTREPO TABORDA MARIA FERNANDA","RODRIGUEZ RODRIGUEZ EMANUEL","SANCHEZ BRAVO ANGEL MATIAS","SANCHEZ HINCAPIE MARIA ANGEL","SANCHEZ PATIÑO MARTHIN","SANCHEZ POLO ANGIE PAOLA","TOBON SALDARRIAGA IRINA","VASCO GIRALDO JUAN MANUEL","VASQUEZ ARANGO EMMANUEL","VIVAS SOJO JHON ALBERT","ZAPATA CAÑOLA EMMANUEL","ZULETA GAVIRIA DULCE MARIA"],
    "6°": ["AGUDELO ISAZA SOFIA","ANGEL BERMUDEZ VERONICA","ARAQUE ORTIZ ANA MARIA","ARROYAVE CHANCI SAMANTHA","BEDOYA ORTIZ ALLISON","BETANCUR MARIN EMANUEL","CANO GRANADA SAMUEL","CARDENAS HERNANDEZ ISABELLA","CARDONA LUNA JERONIMO","CEBALLOS SUAREZ LUCIANA","DOMINGUEZ LOPEZ SABRINA","ESTRADA RUA VIOLETA","GAVIRIA BEDOYA GABRIELA","GUTIERREZ MORA HELLEN","HENAO ALVARINO MAYLINE","IBARGUEN FORONDA MATTIAS","JIMENEZ AGUDELO EMMANUEL","JIMENEZ MUÑOZ LUCIANA","MARQUEZ AGUIRRE THOMAS","MARTINEZ RAVELO JOSE DAVID","MEJIA SIERRA THOMAS","MORENO ARROYO MIGUEL ANGEL","MUÑOZ CARDONA SANTIAGO","NARVAEZ SIERRA ESTEFANIA","OROZCO POLENTINO MOLLY ROUSE","OSORNO VARELAS SALOME","OSPINA CARDENAS JOSEPH DAVID","PEREZ CEBALLOS GERONIMO","PIZA ORREGO SAMUEL","RAIGOSA GUTIERREZ MATTHEW","RENDON MOLINA MARIANGEL","RENTERIA GAMBOA EMANUEL","RIOS ARTEAGA MAXIMILIANO","ROLDAN CALLE SAMUEL","SALAZAR MORENO LUCIANO IGNACIO","SEPULVEDA SIERRA EMILIANO","SILGADO GONZALEZ DULCE MARIA","TABORDA OSORIO MAXIMILIANO","URIBE GARCIA SAMUEL","USMA AGUDELO MAXIMILIANO","VANEGAS MONCADA ANA MARIA","VANEGAS MONCADA MARIA ESTEFANIA","ZAPATA ALVAREZ DYLAN CAMILO"],
    "7°": ["ARENAS GAVIRIA JUANITA","ARENAS ORTIZ MATHIAS","BEDOYA ORTIZ JOHANA","CALLEJAS HINCAPIE TOMAS","CHAVARRIA BELTRAN JUAN ESTEBAN","ECHAVARRIA ALARCON MATIAS","ESCOBAR OROZCO MARIA CAMILA","GARCIA ARAQUE JUAN JOSE","GARCIA RINCON MARIANGEL","GIRALDO ORTIZ EMILY","GONZALEZ CADAVID SUSANA","LOPERA LOPERA JUAN ESTEBAN","MARTINEZ SANMARTIN ISABELLA","MAZUERA BETANCOURT LUIS FERNANDO","MELO RODRIGUEZ ANNIE SOPHIE","MIRA ALVAREZ ISAAC","MONTOYA PLAZA MELISSA","NORIEGA RODELO SAMUEL ANDRES","ORTIZ ARTEAGA MARIA PAULINA","PALACIO SALAZAR THOMÁS ALEXANDER","PAREJA RODRIGUEZ SAMARA","PETRO ZAPATA EMMANUEL","QUINTERO QUINTANA GERONIMO","RENDON MONROY HEILYN XIOMARA","RENDON SALDARRIAGA THOMAS","RODRIGUEZ AGUDELO EMILIANO","ROZO RAMIREZ LAURA ISABELA","SANCHEZ ZAPATA MARIANA","SERNA GUERRA KEREN SAMANTHA","SIERRA ARRIOLA SALOME","SOTO VALENCIA ANA SOFIA","SUAREZ PIPICAY JUAN DAVID","TAMAYO OQUENDO SALOME","TOBON CONTRERAS EMANUEL","TOBON MORALES MARIA ISABEL","VALENCIA SERNA KRIZTAL","VANEGAS CEBALLOS SEBASTIAN","VEGA POLO MATIAS","VELEZ ORTIZ VALERIA","VITAR PATERNINA JOSE ALEJANDRO","VIVAS SOJO JOHANYELIS SOFIA","ZAPATA CUERVO MARIA PAULINA"],
    "8°": ["ALVAREZ TRIANA ANDRES MATIAS","ALVIS JURADO ZAMARA ISABEL","ALZATE PRIETO SALOME","ANGEL BERMUDEZ JULIAN","ARELLAN CASAS JUAN ESTEBAN","ARENAS OSORIO JOSE DAVID","ARISTIZABAL CASTRO MAXIMILIANO","AVALOS CALLEJAS MATIAS","BUITRAGO ALEMAN MATIAS","CARDENAS MOLINA KAROL YISETH","CARTAGENA URREGO JOHAN STIVEN","CASTRILLON LONDOÑO LAURA ISABEL","CASTRO BULA MARIANGEL","CORDOBA MATURANA ISABELLA","CORREA RUIZ JUAN JOSE","CUERVO RESTREPO JULIETHA","DIMAS OLARTE VALERIN SOFIA","DUQUE LONDOÑO SALOME","ESTRADA GIRALDO HAROLD SMITH","GOMEZ GUTIERREZ MARIA ANGEL","GONZALEZ VERENZUELA DARIANNYS VALENTINA","GUZMAN VELASQUEZ JUAN MIGUEL","HERNANDEZ MEDINA JESUS DANIEL","HOYOS MARTINEZ SEBASTIAN","LARA RUBIO JUAN EMMANUEL","LOPEZ FLOREZ JOSE MANUEL","MALDONADO LOPEZ MARIA JOSE","OSPINA ASPRILLA JEREMY","PALACIO JIMENEZ JERONIMO","PARDO GALVIS JERONIMO","PARRA MEJIA THOMAS","QUINTERO GIRALDO JERONIMO","RAIGOZA GALEANO EMMANUEL","ROJANO PEREZ EDUANIS ISABELLA","SALINAS CASTAÑEDA JUANA VALENTINA","VALDES MUÑOZ EMMANUEL","VARGAS BEDOYA MATIAS","VELASQUEZ CUADRADO JESUS DAVID","VILLAMIZAR VILLAMIZAR JORGE ABRAHAM","VILORIA RAMOS SANTIAGO","ZAPATA ZAPATA ALEJANDRO"],
    "9°": ["ACEVEDO MORALES FERNANDA","BRACAMONTE UROSA NICHOLAS LEE","BRAN MARZOLA SAMMY VALENTINA","BRAVO USME ISABELLA","BULA MEJIA DANIELA","CARDONA DIAZ JUAN JOSE","CARRASQUILLA GIL SANTIAGO","CASTRO OCHOA MARIA JOSE","CHANCI USUGA JUAN CAMILO","CORREA ARIAS ALEJANDRO","CRUZ BUSTAMANTE VALENTINA","GARCIA VASQUEZ ANA MARIA","GIRALDO CASTRILLON JUAN SEBASTIAN","GONZALEZ VERENZUELA ARIANE GABRIELA","GUERRERO CORTES EMMANUEL","HENAO MONTOYA ISABELLA","ISAZA MARTINEZ MIGUEL ANGEL","LONDOÑO ORTIZ JUAN MIGUEL","LOPEZ HINCAPIE DILAN ANDRES","LOPEZ VARGAS DANIEL FELIPE","MARIN CEBALLOS JERONIMO","MENDOZA GIRALDO ANGELO","MOLINA MORALES MARIANGEL","PALACIO HOLGUIN SORVIYELI","PANTALEON AGUDELO MIGUEL ANGEL","RAMIREZ ANGEL ALEJANDRO","ROJAS RAMIREZ SAMUEL","RUIZ VALDES MIGUEL ANGEL","SALDARRIAGA MORENO ESTEFANIA","SANCHEZ BRAVO ANGEL EMMANUEL","SUAREZ CARDONA MATEO","SUESCUN JARAMILLO MARIA JOSE","VILLA CAMPOS SARIT ALEJANDRA","VILLA ROJAS MARIA FERNANDA","ZUÑIGA HERAZO GUSTAVO ANDRES"],
    "10°": ["ADARVE ARENAS MARIA JOSÉ","AGUDELO ISAZA SAMUEL","ARAQUE NARANJO MATEO","ARRIETA GARCES JERONIMO OWEN","BEDOYA GRACIANO SEBASTIAN","CALLEJAS HINCAPIE NICOLAS","CARDENAS TABARES ANGIE KATERINE","CARTAYA ARROYO JURIANIS","DURANGO GALLEGO JERONIMO","FORONDA ZAMORA DIEGO ALEJANDRO","GAVIRIA AGUIRRE EMMANUEL","GOMEZ SARMIENTO JERONIMO","LOPERA HERRERA TOMAS","LOPEZ CIFUENTES MARIA FERNANDA","MORENO ARAQUE MARIA LUISA","NAVA RODRIGUEZ AILYN DANIELA","POSADA HERRERA SALOME","RENDON SALDARRIAGA EMMANUEL","SALAZAR CHANCI MANUELA","SIERRA OCHOA ISABELLA","SIERRA OCHOA PAULINA","VELASQUEZ TOBON ESTEFANIA","VERGEL LOTERO ISABELLA","ZAPATA MOLINA EMILY"],
    "11°": ["ACOSTA MONSALVE DULCE MARIA","ALVAREZ CUARTAS VALERIA","ARISTIZABAL CASTRO DARWIN SANTIAGO","CARDONA VELEZ ISABELLA","CASTELLANOS MUÑOZ ISABELLA","CORREA ROJAS MARISOL","FERNANDEZ JARAMILLO JOSE MIGUEL","GARCIA SALAS SALOME","GAVIRIA BEDOYA MARIA ANTONIA","GIRALDO PENAGOS MARYLUNA","GONZALEZ CADAVID JUAN MANUEL","GONZALEZ ESPINAL JUAN MANUEL","HERNANDEZ ECHAVARRIA LUCIANA","LOAIZA ROJAS JERONIMO","LONDOÑO ECHEVERRI MIGUEL ANGEL","LONDOÑO MEZA THOMAS","LOPERA SALDARRIAGA JOSÉ MIGUEL","LOPEZ PARRA MATEO","MAZUERA BETANCOURT AMANDA SOFIA","MORENO ARAQUE MILENA ISABEL","OCAMPO OSORIO NICOLAS","OSPINA ARCOS ISABELLA","PABON MARIN MARIA ANGEL","PINEDA BEDOYA NICOLAS","QUIROZ VASQUEZ MANUELA","SALAMANCA MENDOZA SOFIA","SALAZAR MORENO SEBASTIAN ANDRES","TAPIAS MIRANDA MARIA PAULINA","TEJADA CERVANTES TOMAS","VELEZ REVELO MANUELA","VILLARROEL RIVAS KAMILA NICOLLE","ZAPATA HIDALGO DAHIANA"],
}

FALTAS = {
    "TIPO I": [
        "1. Fijar, destruir, ocultar y/o modificar avisos, afiches, carteleras, y otros mensajes en lugares diferentes a los establecidos.",
        "2. Diligenciar de forma inadecuada los documentos y formatos exigidos por la institución.",
        "3. Presentarse sin uniforme a las diferentes actividades programadas por la institución.",
        "4. Presentar inoportunamente las justificaciones de las ausencias.",
        "5. Acudir a la tienda escolar por fuera de los horarios establecidos o sin la debida autorización.",
        "6. Destruir los jardines, materas y ornamentación en general.",
        "7. Permanecer en las aulas de clase, laboratorio u otros sitios no autorizados en los descansos.",
        "8. Portar inadecuadamente el uniforme dentro y/o fuera de la Institución.",
        "9. Jugar en las aulas, corredores y/o zonas comunes con balones o cualquier elemento que incomoda.",
        "10. Utilizar inadecuadamente los materiales de trabajo y los espacios de la Institución.",
        "11. Tener una postura inadecuada que interrumpa o afecte la disposición del otro en las actividades.",
        "12. Ingresar sin autorización a los sitios restringidos: sala de profesores, laboratorio, sala de sistemas, rectoría.",
        "13. Consumir chicle en la institución y en los lugares donde se haga presencia Institucional.",
        "14. Subirse a los marcos, tableros, muros, pasamanos, ventanas, columnas, vigas, arcos, mallas, árboles o techos.",
        "15. No ingresar o retirarse, sin la debida autorización, del aula de clase o actos comunitarios.",
        "16. Negarse a asistir a los eventos cívicos, culturales, religiosos y demás actividades programadas.",
        "17. Irrespetar e interrumpir el desarrollo de los actos comunitarios con comentarios, silbidos, gritos, bailes u otras acciones que generen desorden.",
        "18. Expresarse en forma escrita en los muros, puertas, sillas, mesas, ventanas, baños u otros lugares no destinados para tal fin.",
        "19. Interrumpir al interlocutor, sin respetar los acuerdos de escucha.",
        "20. Promover o fomentar el desorden e irrespetar el turno en espacios de usos comunitarios.",
        "21. Celebrar inadecuadamente dentro y fuera de la institución cualquier evento arrojando huevos, harina, agua o haciendo bromas.",
        "22. Organizar, realizar y participar en paseos y salidas durante la jornada escolar sin el correspondiente permiso.",
        "23. Usar el servicio de internet en aspectos diferentes a los autorizados por la Institución.",
        "24. Desacatar o rebelarse verbalmente frente a las observaciones y/o recomendaciones de docentes y directivos.",
        "25. Perturbar el normal desarrollo de clases mediante conversaciones, uso de aparatos tecnológicos, gritos, risas, burlas, juegos.",
        "26. Realizar actividades contrarias a las asignadas por los docentes: maquillarse, deambular, peinarse, organizarse las uñas, dormirse.",
        "27. Disponer o dañar objetos o materiales escolares de un compañero.",
        "28. Escuchar radios u otros reproductores de multimedia durante las clases; igualmente hacer uso de celulares sin autorización.",
        "29. Impuntualidad en el horario de ingreso a la Institución Educativa.",
        "30. Impuntualidad a las clases y a los demás actos programados por la institución.",
        "31. Utilizar accesorios no permitidos con el uniforme como gorras, bufandas, licras debajo de la camiseta.",
        "32. Portar y utilizar distractores que perturban las actividades pedagógicas.",
        "33. Permanecer fuera del aula en horas de clase o ausentarse sin autorización del docente.",
        "34. No entregar la información que envía la Institución a los padres de familia y/o acudientes.",
        "35. Ventas al interior de la institución.",
        "36. Arrojar basuras dentro y fuera del aula y en cualquier otro espacio institucional.",
        "37. No contribuir con el aseo del aula o espacios del colegio.",
        "38. Práctica de juegos de azar con apuestas dentro de la institución.",
        "39. Irrespetar los símbolos de la institución o de la nación tales como bandera, escudo e himno.",
        "40. Comer y/o beber alimentos y golosinas en clase o durante la realización de eventos comunitarios sin autorización.",
        "41. Uso inadecuado del refrigerio (botarlo, arrojarlo a los compañeros, negociarlo, entre otros).",
        "42. Recibir materiales, tareas, libros u otros elementos por la malla sin autorización.",
        "43. Entablar conversaciones por la malla con personas que se encuentren al exterior de la Institución.",
        "44. Coger y/o manipular sin autorización el bolso de un compañero.",
        "45. Permanecer dentro de la Institución en horarios diferentes a los de la jornada escolar sin autorización.",
        "46. Arrojar objetos o sustancias desde los balcones o corredores.",
        "47. Agredir verbal y/o gestualmente a cualquier miembro de la comunidad educativa.",
        "48. Generar burlas, apodos, comentarios ofensivos que busquen degradar, humillar, ridiculizar o descalificar a otros.",
        "49. Manifestar el afecto o la sexualidad de manera exagerada dentro de la Institución.",
        "50. Manifestar irrespeto frente a las diferencias sexuales, físicas, intelectuales, étnicas, culturales, religiosas y socioeconómicas.",
        "51. Faltarle al respeto a los compañeros, practicantes, docentes y demás miembros de la comunidad educativa.",
        "52. Agresión relacional: excluir, aislar, difundir rumores o comentarios mal intencionados.",
        "53. Desatender los llamados de atención, correctivos y estrategias impartidas por sus docentes o directivos.",
        "54. Lanzar o decir expresiones o términos soeces o vulgares.",
        "55. Mirar u observar de manera obscena a cualquier miembro de la comunidad educativa.",
        "56. Propiciar y/o participar en juegos bruscos que favorecen conductas agresivas.",
        "57. Coger y/o esconder pertenencias sin permiso: útiles escolares, alimentos, dinero, entre otros.",
    ],
    "TIPO II": [
        "1. Ingresar, salir o ausentarse de la Institución por lugares diferentes a los establecidos sin autorización.",
        "2. Realizar en nombre de la institución bailes, minitecas, bingos, rifas u otras formas de recoger dinero con lucro personal.",
        "3. Presentar un comportamiento indebido durante las salidas donde se haga representación institucional.",
        "4. Usar el uniforme escolar por fuera de la Institución en actividades que vayan en detrimento del buen nombre institucional.",
        "5. Dejar de asistir a la institución sin la debida autorización del padre o acudiente.",
        "6. Atentar contra la infraestructura, ornamentación, equipos, material didáctico, sillas, pupitres u otros bienes. Rayar o escribir en paredes, sillas, puertas, baños.",
        "7. Fraude en tareas, evaluaciones, trabajos y permisos.",
        "8. Negarse a firmar las anotaciones escritas en la ficha de seguimiento o a realizar los descargos correspondientes.",
        "9. Practicar actos de piromanía dentro o fuera de la Institución.",
        "10. Realizar cualquier actividad o acción que genere pánico colectivo (estallidos, explosiones, informaciones y alertas).",
        "11. No presentarse a la institución después de haber dicho en el hogar que asistiría a clase.",
        "12. Practicar el 'tortugazo', esconder, amarrar a las sillas o arrojar las maletas y objetos personales de sus compañeros.",
        "13. Exhibir material pornográfico dentro de las instalaciones de la Institución.",
        "14. Hurto de útiles escolares y pertenencias personales.",
        "15. Presentar como propios trabajos, libros, cuadernos y evaluaciones de otros compañeros.",
        "16. Manipular, esconder, distorsionar información o dar testimonios falsos acerca de cualquier evento o persona.",
        "17. Agredir o intentar agredir físicamente (puñetazos, patadas, empujones, cachetadas, mordiscos, jalón de pelo, golpes) a cualquier miembro de la comunidad.",
        "18. Amenazar o intimidar de hecho o de palabra a cualquier miembro de la comunidad educativa.",
        "19. Crear falsas alarmas y enrarecer el ambiente con sustancias de olor desagradable.",
        "20. Utilizar en forma verbal, escrita o gráfica un vocabulario vulgar e irrespetuoso.",
        "21. Esconder, dañar, amarrar, tomar sin autorización o cambiar los morrales, maletas, enseres de la institución y objetos personales.",
        "22. Iniciar un conflicto en el aula de clase, redes sociales u otros medios tecnológicos.",
        "23. Publicar fotografías propias o ajenas portando el uniforme escolar en posturas vulgares o eróticas.",
        "24. Involucrarse con sus comentarios en situaciones que no tengan que ver directamente con él, afectando la sana convivencia.",
        "25. Involucrar a personas de la institución o de fuera en situaciones que no les competen, desconociendo el conducto regular.",
        "26. Realizar actividades relacionadas con fenómenos como satanismo, la hechicería y/o prácticas mágicas.",
        "27. Estimular a otros para que agredan a un compañero física o verbalmente.",
        "28. Realizar tatuajes, perforaciones o alteraciones físicas a sí mismo o a otros integrantes de la comunidad educativa.",
        "29. Ciberacoso o ciberbullying (intimidación con uso deliberado de tecnologías de información para ejercer maltrato psicológico).",
        "30. Generar acoso escolar (bullying) y cualquier forma de maltrato psicológico, verbal o físico producido entre escolares.",
        "31. Rebelarse de forma agresiva frente a las observaciones y/o recomendaciones de docentes, directivos o personal de apoyo.",
        "32. Porte y/o consumo de alcohol y sustancias psicoactivas dentro de la institución o por fuera portando el uniforme.",
        "33. Porte y/o consumo de vapeadores y/o cigarrillos al interior de la Institución o por fuera portando el uniforme.",
        "34. Realizar y exponer dibujos o expresiones vulgares, irrespetuosas o pornográficas en cualquier sitio de la Institución.",
        "35. Lanzar saliva, alimentos o cualquier tipo de fluido de manera premeditada a un integrante de la comunidad educativa.",
        "36. Cualquier tipo de maltrato animal que cause dolor innecesario, estrés, o la muerte intencionada de un animal.",
        "37. Contacto físico intencional no consentido a cualquier miembro de la comunidad educativa.",
        "38. Hacer insinuaciones a compañeros o a cualquier miembro de la comunidad educativa que pongan en riesgo su integridad.",
        "39. Discriminar, ridiculizar o exponer a cualquier miembro de la comunidad educativa en razón de su identidad sexual, raza, religión o condición económica.",
        "40. Practicar y/o inducir a los estudiantes a participar en juegos o retos como la ballena azul, Charly Charly u otros que atenten contra su integridad.",
        "41. Realizar y/o permitir juegos indebidos en los que no se evidencia el establecimiento de límites de auto respeto.",
        "42. Acosar a los compañeros o miembros de la comunidad educativa en situaciones que vulneren sus derechos humanos, sexuales y reproductivos.",
        "43. Realizar cualquier tipo de publicaciones que atente contra la integridad sexual, dignidad, honra de cualquier miembro de la comunidad.",
        "44. Irrespetar la privacidad, la autonomía, la toma de decisiones, la integridad y seguridad corporal de algún miembro de la comunidad educativa.",
        "45. Desacatar las indicaciones y orientaciones de docentes y directivos después de habérseles llamado la atención de forma verbal o haberle dado directrices claras.",
        "46. Interferir el ingreso a cualquier espacio institucional a algunos de los miembros de la comunidad educativa.",
        "47. Tocar las partes íntimas de los compañeros, generando burla e irrespeto.",
        "48. Uso de medicamentos con fines indebidos.",
        "49. Aspirar otras sustancias como sal, leche en polvo, entre otros.",
        "50. Tomar, publicar o difundir videos y/o fotos de cualquier miembro de la comunidad educativa sin autorización.",
        "51. Elaborar, construir, participar o difundir de forma física o virtual un pasquín, panfleto, perfil o estado que agreda o insulte a cualquier miembro de la comunidad.",
        "52. Reincidir en las manifestaciones de afecto o la sexualidad de manera exagerada dentro de la Institución.",
        "53. Suplantar a un compañero, acudiente o a cualquier miembro de la comunidad educativa, con el fin de evadir responsabilidades.",
    ],
    "TIPO III": [
        "1. Inducir, manipular u obligar a otra(s) persona(s) a cometer actos ilícitos.",
        "2. Retener y/o secuestrar a algún miembro de la comunidad educativa.",
        "3. Acosar, provocar, abusar, explotar y violar sexualmente a cualquier miembro de la comunidad educativa.",
        "4. Presentar comportamientos agresivos y lesivos contra cualquier miembro de la comunidad educativa que genere incapacidad médica.",
        "5. Poseer, consumir, expender y/o traficar sustancias alucinógenas, psicotrópicas, en cualquiera de sus formas.",
        "6. Participar de grescas o peleas en grupo contra algún miembro de la comunidad educativa que generen incapacidad.",
        "7. Portar, usar y/o guardar cualquier clase de arma de fuego, corto punzante, artefactos explosivos, pólvora u otras sustancias que pongan en peligro la vida.",
        "8. Presentarse al establecimiento en estado de embriaguez o bajo el efecto de alucinógenos.",
        "9. Atentar contra la honra y el buen nombre de compañeros, profesores y miembros de la comunidad con falsos testimonios en redes sociales.",
        "10. Emplear cualquier tipo de amenaza, chantaje, extorsión, boleteo, injuria, calumnia o persecución psicológica contra cualquier miembro de la comunidad.",
        "11. Conformar o hacer parte de pandillas o bandas, con fines delictivos o para crear un mal ambiente escolar.",
        "12. Alterar o falsificar, hurtar boletines de calificaciones, registros de asistencia, certificados de estudio, fichas de seguimiento.",
        "13. Hurtar objetos o dinero de los compañeros o demás personas de la comunidad educativa.",
        "14. Estafar o abusar de la confianza de cualquier miembro de la comunidad educativa.",
        "15. Ser cómplice de delitos contra los integrantes de la comunidad educativa.",
        "16. Inducir a los demás o realizar prácticas abusivas, denigrantes, deshonrosas que atenten o violen la libertad sexual y la dignidad de los otros.",
        "17. Utilizar la red electrónica para hacer reclamos soeces, difamar, calumniar, injuriar, amenazar o chantajear a cualquier miembro de la comunidad.",
        "18. Incurrir en delitos como homicidio, acoso sexual, violación, acceso carnal violento, secuestro, extorsión, porte ilegal de armas u otros delitos penalizados.",
        "19. Agredir de forma física a cualquier miembro de la comunidad educativa por su condición sexual, género, religión, etnia, clase social u orientación sexual.",
        "20. Todo acto calificado como delito o penalizado por las leyes colombianas y el Código Penal Colombiano y la Ley de Infancia y Adolescencia.",
    ],
}

# ══════════════════════════════════════════════════════════════════════════════
# PAGE CONFIG
# ══════════════════════════════════════════════════════════════════════════════

# ── Escudo institucional (embebido en base64) ──────────────────────────────
ESCUDO_B64 = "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"

st.set_page_config(
    page_title="Gestión de Suspensiones — I.E. Tomás Carrasquilla",
    page_icon="🏫",  # escudo se muestra en header
    layout="wide",
)

# ══════════════════════════════════════════════════════════════════════════════
# CSS
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
.stApp { background: #f0f2f6; }

/* ── Header ── */
.app-header {
    background: linear-gradient(135deg, #1e3a5f 0%, #2d5a8e 100%);
    border-radius: 14px;
    padding: 20px 28px;
    margin-bottom: 20px;
    display: flex;
    align-items: center;
    gap: 16px;
    box-shadow: 0 4px 15px rgba(30,58,95,0.25);
}
.app-header .icon { font-size: 2.4rem; }
.app-header .title { color: white; font-size: 1.2rem; font-weight: 700; margin: 0; }
.app-header .subtitle { color: rgba(255,255,255,0.72); font-size: 0.78rem; margin: 0; letter-spacing: 0.8px; text-transform: uppercase; }
.app-header .badge {
    margin-left: auto;
    background: rgba(255,255,255,0.15);
    color: white;
    padding: 4px 12px;
    border-radius: 20px;
    font-size: 0.75rem;
    font-weight: 600;
    white-space: nowrap;
}

/* ── Cards ── */
.s-card {
    background: white;
    border-radius: 12px;
    padding: 20px 22px 16px;
    margin-bottom: 14px;
    border: 1px solid #e2e8f0;
    box-shadow: 0 1px 3px rgba(0,0,0,0.06);
}
.s-card-title {
    font-size: 0.72rem;
    font-weight: 700;
    color: #1e3a5f;
    text-transform: uppercase;
    letter-spacing: 1px;
    display: flex;
    align-items: center;
    gap: 6px;
    padding-bottom: 10px;
    margin-bottom: 14px;
    border-bottom: 2px solid #e8f0fe;
}
.s-card-title .dot {
    width: 8px; height: 8px;
    background: #2d5a8e;
    border-radius: 50%;
    display: inline-block;
}

/* ── Metric chips ── */
.metric-row { display: flex; gap: 10px; margin-bottom: 14px; flex-wrap: wrap; }
.metric-chip {
    background: #f0f7ff;
    border: 1px solid #c8dcf5;
    border-radius: 8px;
    padding: 8px 14px;
    text-align: center;
    min-width: 100px;
}
.metric-chip .val { font-size: 1.4rem; font-weight: 700; color: #1e3a5f; line-height: 1; }
.metric-chip .lbl { font-size: 0.68rem; color: #6b7fa3; text-transform: uppercase; letter-spacing: 0.5px; margin-top: 2px; }

/* ── Badges faltas ── */
.badge-f {
    display: inline-block;
    background: #fff0f0;
    color: #c0392b;
    border: 1px solid #f5c6c2;
    border-radius: 5px;
    padding: 2px 8px;
    font-size: 0.75rem;
    font-weight: 600;
    margin: 2px;
}

/* ── Botones ── */
div[data-testid="stButton"] > button {
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.85rem !important;
    transition: all 0.15s !important;
}
div[data-testid="stButton"] > button[kind="primary"] {
    background: linear-gradient(135deg, #1e3a5f, #2d5a8e) !important;
    border: none !important;
    color: white !important;
    box-shadow: 0 3px 10px rgba(30,58,95,0.3) !important;
}
div[data-testid="stButton"] > button[kind="primary"]:hover {
    background: linear-gradient(135deg, #2d5a8e, #1e3a5f) !important;
    box-shadow: 0 5px 14px rgba(30,58,95,0.4) !important;
    transform: translateY(-1px) !important;
}
div[data-testid="stButton"] > button[kind="secondary"] {
    border: 1.5px solid #2d5a8e !important;
    color: #2d5a8e !important;
    background: white !important;
}
div[data-testid="stButton"] > button[kind="secondary"]:hover {
    background: #f0f7ff !important;
}

/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] {
    background: #e8edf5;
    border-radius: 10px;
    padding: 4px;
    gap: 4px;
}
.stTabs [data-baseweb="tab"] {
    border-radius: 7px !important;
    font-weight: 600 !important;
    font-size: 0.88rem !important;
    color: #4a6080 !important;
    padding: 8px 20px !important;
}
.stTabs [aria-selected="true"] {
    background: white !important;
    color: #1e3a5f !important;
    box-shadow: 0 1px 4px rgba(0,0,0,0.1) !important;
}

/* ── Inputs ── */
.stTextInput input, .stSelectbox > div > div, .stNumberInput input, .stTextArea textarea {
    border-radius: 8px !important;
    border: 1.5px solid #d1dae8 !important;
    font-family: 'Inter', sans-serif !important;
}
.stTextInput input:focus, .stTextArea textarea:focus {
    border-color: #2d5a8e !important;
    box-shadow: 0 0 0 3px rgba(45,90,142,0.1) !important;
}

/* ── Sidebar ── */
section[data-testid="stSidebar"] { background: #1e3a5f !important; }
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3,
section[data-testid="stSidebar"] small,
section[data-testid="stSidebar"] label { color: #dce8f5 !important; }
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
    background: #162d4a !important;
    border: 1.5px dashed #4a7ab5 !important;
    border-radius: 8px !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button {
    background: #f0a500 !important;
    color: #1e3a5f !important;
    font-weight: 700 !important;
    border-radius: 6px !important;
    border: none !important;
}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover {
    background: #ffc107 !important;
}

/* ── Tabla historial ── */
.stDataFrame { border-radius: 10px !important; overflow: hidden !important; }

/* ── Footer ── */
.app-footer {
    text-align: center;
    font-size: 0.72rem;
    color: #94a3b8;
    padding: 20px 0 8px;
    margin-top: 16px;
    border-top: 1px solid #e2e8f0;
}

/* ── Separador sección ── */
.sec-divider {
    height: 1px;
    background: linear-gradient(to right, transparent, #d1dae8, transparent);
    margin: 18px 0;
}
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# UTILIDADES
# ══════════════════════════════════════════════════════════════════════════════
DIAS_TEXTO = {1:"UN",2:"DOS",3:"TRES",4:"CUATRO",5:"CINCO",6:"SEIS",7:"SIETE",
              8:"OCHO",9:"NUEVE",10:"DIEZ",11:"ONCE",12:"DOCE",13:"TRECE",
              14:"CATORCE",15:"QUINCE",20:"VEINTE",30:"TREINTA"}
MESES_ES      = {1:"enero",2:"febrero",3:"marzo",4:"abril",5:"mayo",6:"junio",
                 7:"julio",8:"agosto",9:"septiembre",10:"octubre",11:"noviembre",12:"diciembre"}
MESES_ES_CAPS = {k: v.upper() for k, v in MESES_ES.items()}
GRADOS_TEXTO  = {"0°":"TRANSICIÓN","1°":"PRIMERO","2°":"SEGUNDO","3°":"TERCERO",
                 "4°":"CUARTO","5°":"QUINTO","6°":"SEXTO","7°":"SÉPTIMO",
                 "8°":"OCTAVO","9°":"NOVENO","10°":"DÉCIMO","11°":"UNDÉCIMO"}

def fmt_fecha(d: date) -> str:
    return f"{d.day} de {MESES_ES[d.month]} de {d.year}"

def fmt_fecha_corta(d: date) -> str:
    return d.strftime("%d/%m/%Y")

def dias_habiles_entre(inicio: date, fin: date) -> int:
    """Cuenta todos los días calendario entre dos fechas, inclusive."""
    if fin < inicio: return 0
    return (fin - inicio).days + 1

def rango_fechas_texto(inicio: date, fin: date) -> str:
    """Lista TODOS los días calendario entre dos fechas, inclusive."""
    if fin < inicio: return ""
    todos = [inicio + timedelta(n) for n in range((fin - inicio).days + 1)]
    if not todos: return ""
    grupos, mes_actual, grupo_dias = [], (todos[0].year, todos[0].month), [todos[0]]
    for d in todos[1:]:
        clave = (d.year, d.month)
        if clave == mes_actual:
            grupo_dias.append(d)
        else:
            grupos.append((grupo_dias, mes_actual[1], mes_actual[0]))
            mes_actual, grupo_dias = clave, [d]
    grupos.append((grupo_dias, mes_actual[1], mes_actual[0]))
    partes = []
    for i, (dias, mes_num, anio) in enumerate(grupos):
        nums = [str(d.day) for d in dias]
        dia_txt = ", ".join(nums[:-1]) + " Y " + nums[-1] if len(nums) > 1 else nums[0]
        partes.append(f"{dia_txt} DE {MESES_ES_CAPS[mes_num]} DE {anio}" if i == len(grupos)-1
                      else f"{dia_txt} DE {MESES_ES_CAPS[mes_num]}")
    return ", ".join(partes)

def generar_doc(plantilla_bytes: bytes, ctx: dict) -> bytes:
    buf = io.BytesIO()
    tpl = DocxTemplate(io.BytesIO(plantilla_bytes))
    tpl.render(ctx)
    tpl.save(buf)
    return buf.getvalue()

def _construir_lista_faltas(activas):
    resultado = []
    for clave in sorted(activas):
        tipo_k, num_k = clave.rsplit("_", 1)
        tipo_k = tipo_k.replace("_", " ")
        desc = next((". ".join(f.split(". ")[1:]).strip()
                     for f in FALTAS.get(tipo_k, [])
                     if f.split(".")[0].strip() == num_k), "")
        resultado.append({"tipo": tipo_k, "numero": num_k,
                           "descripcion": desc, "etiqueta": f"{tipo_k}, # {num_k}"})
    return resultado

def construir_ctx_desde_reg(reg):
    return {
        "num_resolucion":       reg.get("N° Resolución",""),
        "anio_lectivo":         reg.get("Año Lectivo",""),
        "fecha_resolucion":     reg.get("Fecha Resolución",""),
        "nombre_estudiante":    reg.get("Estudiante",""),
        "grado":                reg.get("Grado",""),
        "grupo":                reg.get("Grupo",""),
        "periodo":              reg.get("Período",""),
        "nombre_acudiente":     reg.get("Acudiente",""),
        "num_dias":             reg.get("Días",""),
        "num_dias_texto":       DIAS_TEXTO.get(int(reg.get("Días","0") or 0), reg.get("Días","")),
        "fecha_inicio":         reg.get("Fecha Inicio",""),
        "fecha_fin":            reg.get("Fecha Fin",""),
        "dias_efectivos":       reg.get("Días Efectivos",""),
        "situacion_notificada": reg.get("Situación",""),
        "faltas_lista":         reg.get("faltas_lista",[]),
        "trabajo_formativo":    reg.get("Trabajo Formativo",""),
        "docente_proceso":      reg.get("Docente",""),
        "fecha_hoy":            fmt_fecha(date.today()),
        "fecha_hoy_corta":      fmt_fecha_corta(date.today()),
        "estudiante":           reg.get("Estudiante",""),
        "resolucion":           reg.get("N° Resolución",""),
        "dias":                 reg.get("Días",""),
        "falta":                reg.get("Situación",""),
        "dias_suspension":      reg.get("Días Efectivos",""),
        "tarea_formativa":      reg.get("Trabajo Formativo",""),
        "docente":              reg.get("Docente",""),
        "acudiente":            reg.get("Acudiente",""),
    }

def generar_excel_registros(registros):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook(); ws = wb.active; ws.title = "Suspensiones"
    C_HDR_BG="1E3A5F"; C_HDR_FG="F8FAFF"; C_PAR="F0F4FA"; C_IMPAR="FFFFFF"; C_ACC="2D5A8E"
    borde = Border(left=Side(style="thin",color="D1DAE8"), right=Side(style="thin",color="D1DAE8"),
                   top=Side(style="thin",color="D1DAE8"), bottom=Side(style="thin",color="D1DAE8"))
    ws.merge_cells("A1:O1"); ws["A1"]="INSTITUCIÓN EDUCATIVA TOMÁS CARRASQUILLA — INFORME DE SUSPENSIONES"
    ws["A1"].font=Font(name="Calibri",bold=True,size=13,color=C_HDR_FG)
    ws["A1"].fill=PatternFill("solid",fgColor=C_HDR_BG)
    ws["A1"].alignment=Alignment(horizontal="center",vertical="center"); ws.row_dimensions[1].height=30
    ws.merge_cells("A2:O2"); ws["A2"]=f"Generado el {date.today().strftime('%d/%m/%Y')}  ·  Total: {len(registros)} registro(s)"
    ws["A2"].font=Font(name="Calibri",italic=True,size=9,color="6B7FA3")
    ws["A2"].fill=PatternFill("solid",fgColor="E8EDF5")
    ws["A2"].alignment=Alignment(horizontal="center",vertical="center"); ws.row_dimensions[2].height=18
    columnas=[("N°",5),("Resolución",13),("Año",8),("Fecha",18),("Estudiante",35),("Grado",10),
              ("Grupo",12),("Período",12),("Acudiente",28),("Días",6),("Inicio",14),("Fin",14),
              ("Días Efectivos",40),("Situación",35),("Docente",20)]
    for ci,(titulo,ancho) in enumerate(columnas,start=1):
        cell=ws.cell(row=3,column=ci,value=titulo.upper())
        cell.font=Font(name="Calibri",bold=True,size=9,color=C_HDR_FG)
        cell.fill=PatternFill("solid",fgColor=C_ACC)
        cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        cell.border=borde
        ws.column_dimensions[get_column_letter(ci)].width=ancho
    ws.row_dimensions[3].height=22
    campos=[None,"N° Resolución","Año Lectivo","Fecha Resolución","Estudiante","Grado","Grupo",
            "Período","Acudiente","Días","Fecha Inicio","Fecha Fin","Días Efectivos","Situación","Docente"]
    centradas={1,2,3,4,6,7,8,10,11,12}
    for fi,reg in enumerate(registros,start=1):
        er=fi+3; fill=PatternFill("solid",fgColor=C_PAR if fi%2==0 else C_IMPAR)
        for ci,campo in enumerate(campos,start=1):
            valor=fi if campo is None else reg.get(campo,"")
            cell=ws.cell(row=er,column=ci,value=valor)
            cell.font=Font(name="Calibri",size=9); cell.fill=fill; cell.border=borde
            cell.alignment=Alignment(horizontal="center" if ci in centradas else "left",
                                     vertical="center",wrap_text=True)
        ws.row_dimensions[er].height=28
    tr=len(registros)+4; ws.merge_cells(f"A{tr}:D{tr}")
    ws[f"A{tr}"]=f"TOTAL DE SUSPENSIONES: {len(registros)}"
    ws[f"A{tr}"].font=Font(name="Calibri",bold=True,size=10,color=C_HDR_FG)
    ws[f"A{tr}"].fill=PatternFill("solid",fgColor=C_HDR_BG)
    ws[f"A{tr}"].alignment=Alignment(horizontal="center",vertical="center")
    ws.row_dimensions[tr].height=22; ws.freeze_panes="A4"
    buf=io.BytesIO(); wb.save(buf); return buf.getvalue()

# ══════════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown("### 📂 Plantillas Word")
    plantilla_citacion   = st.file_uploader("Plantilla Citación (.docx)",   type=["docx"], key="cit")
    plantilla_resolucion = st.file_uploader("Plantilla Resolución (.docx)", type=["docx"], key="res")
    plantillas_ok = plantilla_citacion is not None and plantilla_resolucion is not None
    if plantillas_ok:
        st.success("✅ Ambas plantillas cargadas")
    else:
        faltantes = []
        if not plantilla_citacion:   faltantes.append("Citación")
        if not plantilla_resolucion: faltantes.append("Resolución")
        st.warning(f"Pendiente: {', '.join(faltantes)}")
    st.markdown("---")
    n_reg = len(st.session_state.registros)
    st.markdown(f"**📊 Registros guardados:** `{n_reg}`")
    st.markdown(f"**📅 Hoy:** `{fmt_fecha_corta(date.today())}`")

# ══════════════════════════════════════════════════════════════════════════════
# HEADER
# ══════════════════════════════════════════════════════════════════════════════
n_reg = len(st.session_state.registros)
st.markdown(f"""
<div class="app-header">
  <img src="data:image/png;base64,{ESCUDO_B64}" style="height:62px;width:auto;border-radius:6px;flex-shrink:0;" alt="Escudo I.E. Tomás Carrasquilla">
  <div>
    <div class="title">Institución Educativa Tomás Carrasquilla</div>
    <div class="subtitle">Sistema de Gestión de Resoluciones de Suspensión · Medellín</div>
  </div>
  <div class="badge">📋 {n_reg} registro{'s' if n_reg != 1 else ''} guardado{'s' if n_reg != 1 else ''}</div>
</div>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# TABS PRINCIPALES
# ══════════════════════════════════════════════════════════════════════════════
tab_registro, tab_historial = st.tabs(["📝  Registro de Suspensión", "🗂️  Historial de Registros"])

# ┌─────────────────────────────────────────────────────────────────────────────
# │ TAB 1 — REGISTRO
# └─────────────────────────────────────────────────────────────────────────────
with tab_registro:
    col_left, col_right = st.columns([3, 2], gap="large")

    # ── COLUMNA IZQUIERDA ────────────────────────────────────────────────────
    with col_left:

        # ── Sección 1: Resolución ────────────────────────────────────────────
        st.markdown('<div class="s-card"><div class="s-card-title"><span class="dot"></span>Datos de la Resolución</div>', unsafe_allow_html=True)
        c1, c2, c3 = st.columns([1.2, 1.6, 1])
        with c1:
            num_resolucion = st.text_input("N° Resolución", placeholder="Ej: 142", max_chars=10, key=f"nres_{st.session_state.form_key}")
        with c2:
            fecha_resolucion = st.date_input("Fecha de la Resolución", value=date.today(), key=f"fres_{st.session_state.form_key}")
        with c3:
            anio_lectivo = st.text_input("Año Lectivo", value=str(date.today().year), max_chars=4, key=f"anio_{st.session_state.form_key}")
        st.markdown('</div>', unsafe_allow_html=True)

        # ── Sección 2: Estudiante ────────────────────────────────────────────
        st.markdown('<div class="s-card"><div class="s-card-title"><span class="dot"></span>Datos del Estudiante y Acudiente</div>', unsafe_allow_html=True)

        cg, cn, cf = st.columns([1, 2, 1])
        with cg:
            grado_opciones = ["— Grado —"] + list(ESTUDIANTES.keys())
            grado_sel = st.selectbox("Grado", grado_opciones, index=0, key=f"grd_{st.session_state.form_key}")
            grado = grado_sel if grado_sel != "— Grado —" else None
        with cn:
            busqueda = st.text_input("Buscar estudiante", placeholder="Apellido o nombre…",
                                     disabled=(grado is None), key=f"bus_{st.session_state.form_key}").upper()
            if grado:
                lista_grado = ESTUDIANTES[grado]
                lista_filtrada = [e for e in lista_grado if all(t in e for t in busqueda.split())] if busqueda else lista_grado
                if lista_filtrada:
                    nombre_estudiante = st.selectbox(f"{len(lista_filtrada)} encontrado(s)",
                                                     lista_filtrada, label_visibility="collapsed",
                                                     key=f"est_{st.session_state.form_key}")
                else:
                    st.warning("Sin coincidencias."); nombre_estudiante = ""
            else:
                nombre_estudiante = ""
                st.caption("Selecciona un grado primero.")
        with cf:
            periodo = st.selectbox("Período", ["1° Período","2° Período","3° Período","4° Período"],
                                   index=0, key=f"per_{st.session_state.form_key}")

        c_gr, c_ac = st.columns(2)
        with c_gr:
            grupo = st.text_input("Grupo", placeholder="Ej: SÉPTIMO A", key=f"grp_{st.session_state.form_key}").upper()
        with c_ac:
            nombre_acudiente = st.text_input("Nombre del Acudiente", placeholder="Nombres y apellidos",
                                             key=f"acu_{st.session_state.form_key}").upper()
        st.markdown('</div>', unsafe_allow_html=True)

        # ── Sección 3: Fechas ────────────────────────────────────────────────
        st.markdown('<div class="s-card"><div class="s-card-title"><span class="dot"></span>Fechas de la Suspensión</div>', unsafe_allow_html=True)
        cf1, cf2 = st.columns(2)
        with cf1:
            fecha_inicio = st.date_input("Fecha Inicio", value=date.today(), key=f"fi_{st.session_state.form_key}")
        with cf2:
            fecha_fin = st.date_input("Fecha Fin", value=fecha_inicio, min_value=fecha_inicio, key=f"ff_{st.session_state.form_key}")

        # Calcular directamente desde los widgets ya renderizados
        num_dias_calc       = dias_habiles_entre(fecha_inicio, fecha_fin)
        dias_efectivos_auto = rango_fechas_texto(fecha_inicio, fecha_fin)
        num_dias_texto      = DIAS_TEXTO.get(num_dias_calc, str(num_dias_calc))

        cd, cde = st.columns(2)
        with cd:
            # Clave incluye fechas para forzar re-render cuando cambian
            st.text_input("Días de suspensión", value=str(num_dias_calc),
                          disabled=True,
                          key=f"nd_{fecha_inicio}_{fecha_fin}_{st.session_state.form_key}")
        with cde:
            dias_efectivos_edit = st.text_area(
                "Días efectivos (texto)", value=dias_efectivos_auto,
                height=90,
                key=f"de_{fecha_inicio}_{fecha_fin}_{st.session_state.form_key}",
                help="Se calcula automáticamente; editable si necesitas ajustar festivos")
        st.markdown('</div>', unsafe_allow_html=True)

        # ── Sección 5: Formativo ─────────────────────────────────────────────
        st.markdown('<div class="s-card"><div class="s-card-title"><span class="dot"></span>Componente Formativo y Proceso</div>', unsafe_allow_html=True)
        ct1, ct2 = st.columns(2)
        with ct1:
            trabajo_formativo = st.text_input("Trabajo formativo asignado",
                                              placeholder="Ej: IMPORTANCIA DEL CUMPLIMIENTO DE LAS NORMAS",
                                              key=f"tf_{st.session_state.form_key}").upper()
        with ct2:
            docente_proceso = st.text_input("Docente que inició el proceso",
                                            placeholder="Ej: JADY",
                                            key=f"dp_{st.session_state.form_key}").upper()
        st.markdown('</div>', unsafe_allow_html=True)

    # ── COLUMNA DERECHA ──────────────────────────────────────────────────────
    with col_right:

        # ── Sección 4: Faltas ────────────────────────────────────────────────
        st.markdown('<div class="s-card"><div class="s-card-title"><span class="dot"></span>Situación — Manual de Convivencia</div>', unsafe_allow_html=True)
        tipo_tabs = st.tabs(["TIPO I", "TIPO II", "TIPO III"])
        for tab, tipo in zip(tipo_tabs, ["TIPO I", "TIPO II", "TIPO III"]):
            with tab:
                busq_falta = st.text_input(f"Filtrar {tipo}", placeholder="Palabra clave…",
                                           key=f"bf_{tipo}", label_visibility="collapsed").lower()
                lista_f = [f for f in FALTAS[tipo] if not busq_falta or busq_falta in f.lower()]
                with st.container(height=240):
                    for falta in lista_f:
                        num_f   = falta.split(".")[0].strip()
                        clave   = f"{tipo}_{num_f}"
                        checked = clave in st.session_state.faltas_sel
                        if st.checkbox(falta, value=checked, key=f"chk_{clave}_{st.session_state.form_key}"):
                            if clave not in st.session_state.faltas_sel:
                                st.session_state.faltas_sel.append(clave)
                        else:
                            if clave in st.session_state.faltas_sel:
                                st.session_state.faltas_sel.remove(clave)

        faltas_activas = sorted(set(st.session_state.faltas_sel))
        if faltas_activas:
            badges = " ".join([f'<span class="badge-f">{k.replace("_"," #")}</span>' for k in sorted(faltas_activas)])
            st.markdown(f"<div style='margin:8px 0 4px'><b>Seleccionadas:</b> {badges}</div>", unsafe_allow_html=True)
            partes = {}
            for clave in sorted(faltas_activas):
                tipo_k, num_k = clave.rsplit("_", 1)
                partes.setdefault(tipo_k, []).append(num_k)
            situacion_auto = "; ".join([f"{t}: #{', #'.join(ns)}" for t, ns in partes.items()])
        else:
            situacion_auto = ""

        situacion_notificada = st.text_area("Resumen de la situación (editable)", value=situacion_auto,
                                            height=72, key=f"sn_{st.session_state.form_key}_{len(faltas_activas)}")
        st.markdown('</div>', unsafe_allow_html=True)

        # ── CONTEXTO ─────────────────────────────────────────────────────────
        grado_texto = GRADOS_TEXTO.get(grado, grado or "")
        ctx = {
            "num_resolucion":       num_resolucion.strip(),
            "anio_lectivo":         anio_lectivo.strip(),
            "fecha_resolucion":     fmt_fecha(fecha_resolucion),
            "nombre_estudiante":    nombre_estudiante.strip() if nombre_estudiante else "",
            "grado":                grado_texto,
            "grupo":                grupo.strip(),
            "nombre_acudiente":     nombre_acudiente.strip(),
            "periodo":              periodo,
            "num_dias":             str(num_dias_calc),
            "num_dias_texto":       num_dias_texto,
            "fecha_inicio":         fmt_fecha(fecha_inicio),
            "fecha_fin":            fmt_fecha(fecha_fin),
            "dias_efectivos":       dias_efectivos_edit.upper().strip() if dias_efectivos_edit else "",
            "situacion_notificada": situacion_notificada.upper().strip(),
            "faltas_lista":         _construir_lista_faltas(faltas_activas),
            "trabajo_formativo":    trabajo_formativo.strip(),
            "docente_proceso":      docente_proceso.strip(),
            "fecha_hoy":            fmt_fecha(date.today()),
            "fecha_hoy_corta":      fmt_fecha_corta(date.today()),
            "estudiante":           nombre_estudiante.strip() if nombre_estudiante else "",
            "resolucion":           num_resolucion.strip(),
            "dias":                 str(num_dias_calc),
            "falta":                situacion_notificada.upper().strip(),
            "dias_suspension":      dias_efectivos_edit.upper().strip(),
            "tarea_formativa":      trabajo_formativo.strip(),
            "docente":              docente_proceso.strip(),
            "acudiente":            nombre_acudiente.strip(),
        }

        campos_vacios = [k for k, v in {
            "N° Resolución":        ctx["num_resolucion"],
            "Estudiante":           ctx["nombre_estudiante"],
            "Situación notificada": ctx["situacion_notificada"],
            "Trabajo formativo":    ctx["trabajo_formativo"],
            "Docente":              ctx["docente_proceso"],
        }.items() if not v]

        # ── Métricas rápidas ─────────────────────────────────────────────────
        if ctx["nombre_estudiante"]:
            st.markdown(f"""
            <div class="metric-row">
              <div class="metric-chip"><div class="val">{st.session_state.get("_num_dias_calc", 0)}</div><div class="lbl">Días</div></div>
              <div class="metric-chip"><div class="val">{len(faltas_activas)}</div><div class="lbl">Faltas</div></div>
              <div class="metric-chip"><div class="val">{ctx["periodo"].split()[0]}</div><div class="lbl">Período</div></div>
            </div>""", unsafe_allow_html=True)

        # ── Botones de acción ────────────────────────────────────────────────
        st.markdown('<div class="s-card">', unsafe_allow_html=True)

        def ok_para_generar():
            if campos_vacios:
                st.error(f"⚠️ Completa: **{', '.join(campos_vacios)}**")
                return False
            if not plantillas_ok:
                st.error("⚠️ Carga las plantillas .docx en la barra lateral.")
                return False
            return True

        nombre_safe = ctx["nombre_estudiante"].replace(" ","_") or "estudiante"
        reso_safe   = ctx["num_resolucion"] or "000"

        # Guardar + Limpiar
        cs, cl = st.columns([3, 1])
        with cs:
            if st.button("💾  Guardar en Historial", use_container_width=True, type="primary"):
                if not ctx["nombre_estudiante"]:
                    st.error("Selecciona un estudiante.")
                elif not ctx["num_resolucion"]:
                    st.error("Ingresa el N° de resolución.")
                elif any(r["N° Resolución"] == ctx["num_resolucion"] for r in st.session_state.registros):
                    st.warning(f"Resolución N° {ctx['num_resolucion']} ya existe en el historial.")
                else:
                    st.session_state.registros.append({
                        "N° Resolución":     ctx["num_resolucion"],
                        "Año Lectivo":       ctx["anio_lectivo"],
                        "Fecha Resolución":  ctx["fecha_resolucion"],
                        "Estudiante":        ctx["nombre_estudiante"],
                        "Grado":             ctx["grado"],
                        "Grupo":             ctx["grupo"],
                        "Período":           ctx["periodo"],
                        "Acudiente":         ctx["nombre_acudiente"],
                        "Días":              ctx["num_dias"],
                        "Fecha Inicio":      ctx["fecha_inicio"],
                        "Fecha Fin":         ctx["fecha_fin"],
                        "Días Efectivos":    ctx["dias_efectivos"],
                        "Situación":         ctx["situacion_notificada"],
                        "Trabajo Formativo": ctx["trabajo_formativo"],
                        "Docente":           ctx["docente_proceso"],
                        "faltas_lista":      ctx["faltas_lista"],
                    })
                    guardar_historial(st.session_state.registros)
                    st.success(f"✅ **{ctx['nombre_estudiante']}** guardado — Res. {ctx['num_resolucion']}")
        with cl:
            if st.button("🧹 Limpiar", use_container_width=True, help="Limpiar formulario"):
                st.session_state.form_key += 1
                st.session_state.faltas_sel = []
                # Limpiar también los estados de checkboxes del form_key anterior
                keys_to_del = [k for k in st.session_state if k.startswith("chk_")]
                for k in keys_to_del:
                    del st.session_state[k]
                st.rerun()


        st.markdown('</div>', unsafe_allow_html=True)

# ┌─────────────────────────────────────────────────────────────────────────────
# │ TAB 2 — HISTORIAL
# └─────────────────────────────────────────────────────────────────────────────
with tab_historial:
    import pandas as pd

    # ── Métricas resumen ─────────────────────────────────────────────────────
    total = len(st.session_state.registros)
    grados_unicos = len(set(r.get("Grado","") for r in st.session_state.registros)) if total else 0
    dias_total = sum(int(r.get("Días","0") or 0) for r in st.session_state.registros)

    m1, m2, m3, m4 = st.columns(4)
    for col, val, lbl, icon in [
        (m1, total, "Suspensiones", "📋"),
        (m2, grados_unicos, "Grados involucrados", "🎓"),
        (m3, dias_total, "Días totales", "📅"),
        (m4, HISTORIAL_FILE.name, "Archivo de datos", "💾"),
    ]:
        with col:
            st.metric(label=f"{icon} {lbl}", value=val)

    st.markdown('<div class="sec-divider"></div>', unsafe_allow_html=True)

    # ── Controles ────────────────────────────────────────────────────────────
    hc1, hc2, hc3 = st.columns([2, 2, 1])
    with hc1:
        busq_hist = st.text_input("🔍  Buscar en historial",
                                  placeholder="Nombre, resolución, grado…").upper()
    with hc2:
        if st.session_state.registros:
            excel_bytes = generar_excel_registros(st.session_state.registros)
            st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
            st.download_button("📊  Exportar todo a Excel", data=excel_bytes,
                file_name=f"Informe_Suspensiones_{date.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, type="primary")
        else:
            st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
            st.button("📊  Exportar a Excel", disabled=True, use_container_width=True)
    with hc3:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        if st.button("🗑️  Limpiar todo", use_container_width=True,
                     help="Eliminar todos los registros permanentemente"):
            st.session_state.registros = []
            guardar_historial([])
            st.rerun()

    # ── Tabla ────────────────────────────────────────────────────────────────
    if st.session_state.registros:
        cols_tabla = ["N° Resolución","Fecha Resolución","Estudiante","Grado",
                      "Grupo","Período","Días","Fecha Inicio","Fecha Fin","Situación","Docente"]
        df = pd.DataFrame(st.session_state.registros)[cols_tabla]

        if busq_hist:
            mask = df.apply(lambda row: row.astype(str).str.contains(busq_hist, case=False).any(), axis=1)
            df = df[mask]

        st.caption(f"Mostrando **{len(df)}** de **{total}** registro(s) · archivo: `{HISTORIAL_FILE.name}`")
        st.dataframe(df, use_container_width=True, hide_index=True,
                     height=min(44*len(df)+44, 420),
                     column_config={
                         "N° Resolución":    st.column_config.TextColumn("Res.", width="small"),
                         "Fecha Resolución": st.column_config.TextColumn("Fecha", width="medium"),
                         "Estudiante":       st.column_config.TextColumn("Estudiante", width="large"),
                         "Grado":            st.column_config.TextColumn("Grado", width="small"),
                         "Grupo":            st.column_config.TextColumn("Grupo", width="small"),
                         "Período":          st.column_config.TextColumn("Período", width="small"),
                         "Días":             st.column_config.NumberColumn("Días", width="small"),
                         "Fecha Inicio":     st.column_config.TextColumn("Inicio", width="medium"),
                         "Fecha Fin":        st.column_config.TextColumn("Fin", width="medium"),
                         "Situación":        st.column_config.TextColumn("Situación", width="large"),
                         "Docente":          st.column_config.TextColumn("Docente", width="medium"),
                     })

        # ── Generar desde historial ──────────────────────────────────────────
        st.markdown('<div class="sec-divider"></div>', unsafe_allow_html=True)
        st.markdown("**📄 Generar documentos desde el historial**")

        opciones_hist = {
            f"Res. {r['N° Resolución']}  —  {r['Estudiante']}  ({r['Fecha Resolución']})": i
            for i, r in enumerate(st.session_state.registros)
        }
        sel_label = st.selectbox("Selecciona un registro:", list(opciones_hist.keys()),
                                 label_visibility="collapsed")
        sel_idx   = opciones_hist[sel_label]
        reg_sel   = st.session_state.registros[sel_idx]
        ctx_hist  = construir_ctx_desde_reg(reg_sel)
        n_safe    = ctx_hist["nombre_estudiante"].replace(" ","_") or "estudiante"
        r_safe    = ctx_hist["num_resolucion"] or "000"

        # Tarjeta del registro seleccionado
        st.markdown(f"""
        <div class="s-card" style="background:#f0f7ff;border-color:#c8dcf5;">
          <div style="display:flex;gap:24px;flex-wrap:wrap;font-size:0.85rem;">
            <div><b>👤 Estudiante:</b> {reg_sel.get('Estudiante','—')}</div>
            <div><b>🎓 Grado:</b> {reg_sel.get('Grado','—')}</div>
            <div><b>📋 Res.:</b> {reg_sel.get('N° Resolución','—')}</div>
            <div><b>📅 Días:</b> {reg_sel.get('Días','—')}</div>
            <div><b>⚠️ Situación:</b> {reg_sel.get('Situación','—')[:60]}{'…' if len(reg_sel.get('Situación',''))>60 else ''}</div>
          </div>
        </div>""", unsafe_allow_html=True)

        h1, h2, h3, h4 = st.columns(4)
        with h1:
            if st.button("Citacion", key="hist_cit", use_container_width=True, disabled=not plantillas_ok):
                with st.spinner("Generando…"):
                    doc = generar_doc(plantilla_citacion.read(), ctx_hist)
                st.download_button("Descargar Citacion", data=doc,
                    file_name=f"Citacion_{r_safe}_{n_safe}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True, key="dl_h_cit")
        with h2:
            if st.button("Resolucion", key="hist_res", use_container_width=True, disabled=not plantillas_ok):
                with st.spinner("Generando…"):
                    doc = generar_doc(plantilla_resolucion.read(), ctx_hist)
                st.download_button("Descargar Resolucion", data=doc,
                    file_name=f"Resolucion_{r_safe}_{n_safe}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True, key="dl_h_res")
        with h3:
            if st.button("Citacion + Resolucion ZIP", key="hist_zip", use_container_width=True, disabled=not plantillas_ok):
                with st.spinner("Generando…"):
                    cit = generar_doc(plantilla_citacion.read(),  ctx_hist)
                    res = generar_doc(plantilla_resolucion.read(), ctx_hist)
                    buf = io.BytesIO()
                    with zipfile.ZipFile(buf,"w",zipfile.ZIP_DEFLATED) as zf:
                        zf.writestr(f"Citacion_{r_safe}_{n_safe}.docx",   cit)
                        zf.writestr(f"Resolucion_{r_safe}_{n_safe}.docx", res)
                st.download_button("Descargar ZIP", data=buf.getvalue(),
                    file_name=f"Documentos_{r_safe}_{n_safe}.zip",
                    mime="application/zip", use_container_width=True, key="dl_h_zip")
        with h4:
            if st.button(f"Eliminar Res. {reg_sel['N° Resolución']}",
                         use_container_width=True, key="hist_del"):
                st.session_state.registros.pop(sel_idx)
                guardar_historial(st.session_state.registros)
                st.rerun()

    else:
        st.markdown("""
        <div style="text-align:center;padding:60px 0;color:#94a3b8;">
          <div style="font-size:3.5rem;margin-bottom:12px;">📂</div>
          <div style="font-size:1rem;font-weight:600;margin-bottom:6px;">Sin registros aún</div>
          <div style="font-size:0.85rem;">Ve a la pestaña <b>Registro de Suspensión</b>,
          completa el formulario y presiona <b>💾 Guardar en Historial</b>.</div>
        </div>""", unsafe_allow_html=True)

# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown(
    '<div class="app-footer">Creado por el· Ing de Sistemas · '
    'Eduardo Andrés Cruz García &copy; 2026</div>',
    unsafe_allow_html=True,
)
