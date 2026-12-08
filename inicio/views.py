from django.shortcuts import render
from openpyxl import load_workbook
from pathlib import Path
from django.conf import settings

def index(request):
    
    # Ruta del archivo Excel
    ruta_excel = (Path(settings.BASE_DIR) / 'inicio' / 'data' / 'datos.xlsx')

    alumnos = []

    # Abrir el archivo Excel
    libro = load_workbook(filename=ruta_excel,data_only=False)

    # Seleccionar la primera hoja
    hoja = libro.active

    # Recorrer los registros desde la fila 2
    for fila in hoja.iter_rows(min_row=2, values_only=True):

        # Evitar filas completamente vacías
        if not fila or not fila[0]:
            continue

        nombre = fila[0]
        grado = fila[1]
        calificacion1 = fila[2]
        calificacion2 = fila[3]
        calificacion3 = fila[4]

        # Calcular el promedio en Python
        calificaciones = [
            calificacion1,
            calificacion2,
            calificacion3
        ]

        if all(isinstance(n, (int, float)) for n in calificaciones):

            promedio = round(sum(calificaciones) / 3, 2)

            # Criterio de aprobación: 6.00
            estatus = (
                'Aprobado'
                if promedio >= 6
                else 'Reprobado'
            )

            alumnos.append({
                'nombre': nombre,
                'grado': grado,
                'calificacion1': calificacion1,
                'calificacion2': calificacion2,
                'calificacion3': calificacion3,
                'promedio': promedio,
                'estatus': estatus
            })

    libro.close()

    contexto = {
        'alumnos': alumnos,
        'total_alumnos': len(alumnos)
    }

    return render(request, 'index.html', contexto)