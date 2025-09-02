import openpyxl
from openpyxl import Workbook

# Crear un nuevo libro de Excel
wb = Workbook()

# Crear y seleccionar la hoja 'Planeación Tecnología'
ws = wb.create_sheet(title='Planeación Tecnología')

# Títulos de las columnas
column_titles = [
    'SEMANA', 'NOMBRE DEL MEDIADOR', 'ZONA ESCOLAR', 'REGIÓN ESCOLAR', 'GRADO Y GRUPO',
    'PERIODO DE APLICACIÓN', 'CICLO ESCOLAR', 'CAMPO DE FORMACIÓN ACADÉMICA', 'TRANSVERSALIDAD',
    'PROPÓSITO DEL BLOQUE', 'COMPETENCIAS DISCIPLINARES', 'UNIDAD', 'TEMA', 'DIAGNÓSTICO',
    'TIEMPO DE APLICACIÓN', 'EJE TEMÁTICO', 'APRENDIZAJES ESPERADOS',
    'INICIO 1', 'DESARROLLO 1', 'CIERRE 1', 'RECURSOS DIDÁCTICOS 1', 'LUGAR 1', 'EVIDENCIA 1', 'EVALUACIÓN 1',
    'INICIO 2', 'DESARROLLO 2', 'CIERRE 2', 'RECURSOS DIDÁCTICOS 2', 'LUGAR 2', 'EVIDENCIA 2', 'EVALUACIÓN 2',
    'INICIO 3', 'DESARROLLO 3', 'CIERRE 3', 'RECURSOS DIDÁCTICOS 3', 'LUGAR 3', 'EVIDENCIA 3', 'EVALUACIÓN 3',
    'INICIO 4', 'DESARROLLO 4', 'CIERRE 4', 'RECURSOS DIDÁCTICOS 4', 'LUGAR 4', 'EVIDENCIA 4', 'EVALUACIÓN 4',
    'INICIO 5', 'DESARROLLO 5', 'CIERRE 5', 'RECURSOS DIDÁCTICOS 5', 'LUGAR 5', 'EVIDENCIA 5', 'EVALUACIÓN 5',
    'INICIO 6', 'DESARROLLO 6', 'CIERRE 6', 'RECURSOS DIDÁCTICOS 6', 'LUGAR 6', 'EVIDENCIA 6', 'EVALUACIÓN 6',
    'INICIO 7', 'DESARROLLO 7', 'CIERRE 7', 'RECURSOS DIDÁCTICOS 7', 'LUGAR 7', 'EVIDENCIA 7', 'EVALUACIÓN 7',
    'TAREA', 'OBSERVACIONES DEL DOCENTE', 'ADECUACIONES CURRICULARES', 'OBSERVACIONES Y/O RECOMENDACIONES DEL TITULAR DEL DEPARTAMENTO DE PLANEACIÓN'
]

# Añadir los títulos de las columnas
ws.append(column_titles)
data_week_1 = [
    '5', 'Gema Lizeth Sosa García', '14', '10', '3ro. de bachillerto',
    '19 al 23 de agosto del 2024', '2024 - 2025', 'Tecnología', 'Tecnología, Matemáticas, Ciencias',
    'Fomentar en los estudiantes la comprensión del uso de listas y la interacción con datos en Scratch.',
    'Desarrollar habilidades en programación mediante la creación de aplicaciones interactivas que manejen listas y datos.',
    '1', 'Uso de la Nube y Códigos QR',  # La unidad siempre será la unidad 1

    # Actividad 1
    'Los estudiantes crearán un programa que utilice listas para almacenar nombres de frutas. Deberán mostrar la lista completa y permitir que el usuario agregue una nueva fruta a la lista utilizando el bloque "unir". Se fomentará la interacción al pedir al usuario que ingrese su fruta favorita y se deberá verificar si está en la lista.',

    # Tiempo de aplicación
    '4 horas',  # Tiempo de aplicación actualizado a 4 horas, dividido en sesiones para garantizar una comprensión adecuada.

    # Eje temático y aprendizajes esperados
    'Uso de listas y manejo de datos en programación con Scratch',  # Focalizándose en habilidades prácticas de programación.
    'Comprensión y aplicación del uso de listas en proyectos de Scratch',  # Objetivo de aplicar lo aprendido en un proyecto práctico.

    # Actividades para Sesión 1
    # 'Inicio'
    'Introducción al uso de listas en Scratch. Se presentará el concepto y se discutirán ejemplos de uso en la programación.',  
    # 'Desarrollo'
    'Los estudiantes comenzarán a crear su programa de frutas, utilizando listas para almacenar y mostrar información.',  
    # 'Cierre', 
    'Reflexión sobre la importancia de las listas en programación y cómo facilitan la organización de datos.',  
    # 'Recursos',
    'Computadora y acceso a Scratch. Los estudiantes trabajarán en sus computadoras para realizar la actividad.',  
    # 'Lugar',
    'Centro de cómputo. Se utilizará un espacio adecuado para las actividades de programación.',  
    # 'Evidencia', 
    'Capturas de pantalla del código y la lista de frutas. Los estudiantes documentarán su proceso en un documento Word.',  
    # 'Evaluación', 
    'Evaluación de la correcta implementación de las listas y la interacción con el usuario. Se considerará la creatividad y funcionalidad del programa.',  

    # Actividades para Sesión 2
    # 'Inicio',
    'Presentación del programa de "Encuentra la Fruta". Se explicarán los pasos para crear el juego en Scratch.',  
    # 'Desarrollo',
    'Los estudiantes programarán un juego donde el usuario debe adivinar una fruta seleccionada aleatoriamente de la lista. Se utilizarán condicionales para validar las respuestas.',  
    # 'Cierre',
    'Revisión de los juegos creados y discusión sobre la lógica utilizada para las comparaciones.',  
    # 'Recursos',
    'Computadora y acceso a Scratch. Cada estudiante utilizará su computadora para trabajar en el proyecto.',  
    # 'Lugar',
    'Centro de cómputo. Este espacio es adecuado para el aprendizaje práctico y colaborativo.',  
    # 'Evidencia',
    'Capturas de pantalla del juego y del código. Los estudiantes documentarán su proceso en un documento Word.',  
    # 'Evaluación',
    'Evaluación de la funcionalidad del juego. Se considerará la creatividad y la claridad de las instrucciones al usuario.',  

    # Actividades para Sesión 3
    # 'Inicio', 
    'Introducción a la actividad del "Creador de Listas". Se explicarán los pasos para crear un programa que maneje diferentes listas.',  
    # 'Desarrollo',
    'Los estudiantes crearán un programa que permita al usuario crear su propia lista de tareas y que pueda agregar y eliminar elementos.',  
    # 'Cierre',
    'Revisión de las listas creadas y discusión sobre cómo mejorar la gestión de tareas.',  
    # 'Recursos',
    'Computadora y acceso a Scratch. Los estudiantes necesitarán acceso a sus proyectos en Scratch.',  
    # 'Lugar',
    'Centro de cómputo. Este entorno facilitará el trabajo colaborativo.',  
    # 'Evidencia',
    'Proyectos donde el usuario puede interactuar con la lista de tareas. Se documentará el proceso mediante capturas de pantalla.',  
    # 'Evaluación',
    'Evaluación de la correcta implementación de la lista y la funcionalidad del programa. Se valorará la facilidad de uso.',  

    # Actividades para Sesión 4
    # 'Inicio',
    'Introducción al "Juego de Memoria con Listas". Se presentarán los pasos para desarrollar el juego en Scratch.',  
    # 'Desarrollo', 
    'Los estudiantes crearán un juego de memoria que muestre una lista de palabras y que pida al usuario recordar y seleccionar palabras.',  
    # 'Cierre',
    'Presentación de los juegos creados y evaluación del trabajo. Cada estudiante compartirá su juego y se dará retroalimentación.',  
    # 'Recursos',
    'Computadora y acceso a Scratch. Se utilizarán los recursos necesarios para desarrollar el juego.',  
    # 'Lugar',
    'Centro de cómputo. Este espacio será ideal para la práctica individual y la colaboración.',  
    # 'Evidencia',
    'Juegos funcionales de memoria. Cada estudiante documentará su juego y las interacciones creadas.',  
    # 'Evaluación',
    'Evaluación de los juegos presentados. Se considerará la creatividad, la interacción y la funcionalidad del juego.',  
    # Actividades para Sesión 5
    # 'Inicio',
    'Introducción al "Juego de Memoria con Listas". Se presentarán los pasos para desarrollar el juego en Scratch.',  
    # 'Desarrollo', 
    'Los estudiantes crearán un juego de memoria que muestre una lista de palabras y que pida al usuario recordar y seleccionar palabras.',  
    # 'Cierre',
    'Presentación de los juegos creados y evaluación del trabajo. Cada estudiante compartirá su juego y se dará retroalimentación.',  
    # 'Recursos',
    'Computadora y acceso a Scratch. Se utilizarán los recursos necesarios para desarrollar el juego.',  
    # 'Lugar',
    'Centro de cómputo. Este espacio será ideal para la práctica individual y la colaboración.',  
    # 'Evidencia',
    'Juegos funcionales de memoria. Cada estudiante documentará su juego y las interacciones creadas.',  
    # 'Evaluación',
    'Evaluación de los juegos presentados. Se considerará la creatividad, la interacción y la funcionalidad del juego.',  
    # Actividades para Sesión 6
    # 'Inicio',
    'Introducción al "Juego de Memoria con Listas". Se presentarán los pasos para desarrollar el juego en Scratch.',  
    # 'Desarrollo', 
    'Los estudiantes crearán un juego de memoria que muestre una lista de palabras y que pida al usuario recordar y seleccionar palabras.',  
    # 'Cierre',
    'Presentación de los juegos creados y evaluación del trabajo. Cada estudiante compartirá su juego y se dará retroalimentación.',  
    # 'Recursos',
    'Computadora y acceso a Scratch. Se utilizarán los recursos necesarios para desarrollar el juego.',  
    # 'Lugar',
    'Centro de cómputo. Este espacio será ideal para la práctica individual y la colaboración.',  
    # 'Evidencia',
    'Juegos funcionales de memoria. Cada estudiante documentará su juego y las interacciones creadas.',  
    # 'Evaluación',
    'Evaluación de los juegos presentados. Se considerará la creatividad, la interacción y la funcionalidad del juego.',  
    # Actividades para Sesión 7
    # 'Inicio',
    'Introducción al "Juego de Memoria con Listas". Se presentarán los pasos para desarrollar el juego en Scratch.',  
    # 'Desarrollo', 
    'Los estudiantes crearán un juego de memoria que muestre una lista de palabras y que pida al usuario recordar y seleccionar palabras.',  
    # 'Cierre',
    'Presentación de los juegos creados y evaluación del trabajo. Cada estudiante compartirá su juego y se dará retroalimentación.',  
    # 'Recursos',
    'Computadora y acceso a Scratch. Se utilizarán los recursos necesarios para desarrollar el juego.',  
    # 'Lugar',
    'Centro de cómputo. Este espacio será ideal para la práctica individual y la colaboración.',  
    # 'Evidencia',
    'Juegos funcionales de memoria. Cada estudiante documentará su juego y las interacciones creadas.',  
    # 'Evaluación',
    'Evaluación de los juegos presentados. Se considerará la creatividad, la interacción y la funcionalidad del juego.',  



    # Tarea
    'Continuar trabajando en la actividad del "Creador de Listas", añadiendo más funcionalidades como la opción de ordenar la lista. También se pueden realizar proyectos adicionales que utilicen listas en Scratch.',  
    'Observaciones sobre el progreso y participación de los estudiantes durante las actividades. Se llevará un registro del comportamiento y la colaboración.',  
    'Adecuaciones para estudiantes con necesidades educativas especiales. Se ofrecerán adaptaciones según las necesidades de cada estudiante.',  
    'Recomendaciones para mejorar la comprensión de listas y la programación. Se proporcionarán recursos adicionales y guías para que los estudiantes sigan aprendiendo.',  
]




# Añadir los datos de la segunda semana
ws.append(data_week_1)
ws.append(data_week_2)
ws.append(data_week_3)
ws.append(data_week_4)
ws.append(data_week_5)
ws.append(data_week_6)
ws.append(data_week_7)
ws.append(data_week_8)
ws.append(data_week_9)


# Añadir los datos de la tercera semana
# Guardar el archivo generado
wb.save('plan-bac3-1.xlsx')