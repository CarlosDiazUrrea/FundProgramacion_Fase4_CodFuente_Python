from docx import Document

report = Document()
report.add_heading('Informe de Procedimiento - Fase4_Problema3_CodInicial.py', level=1)
report.add_paragraph('Este informe describe las correcciones realizadas en el código fuente de Python, las intervenciones del usuario y la verificación final del script.')

report.add_heading('1. Intervenciones del usuario', level=2)
report.add_paragraph('1.1 El usuario solicitó revisar el código línea por línea y detectar errores de sintaxis y lógica.')
report.add_paragraph('1.2 El usuario pidió corregir el campo "horas" de Luis Pérez eliminando las comillas para que fuera un número entero.')
report.add_paragraph('1.3 Se solicitó eliminar + " Bruto" de la función calcular_bruto para devolver solamente el valor numérico.')
report.add_paragraph('1.4 El usuario indicó que se digitó mal el nombre de la constante y pidió corregir TASA_DESCUENTO_INCORRECTA por TASA_DESCUENTO.')
report.add_paragraph('1.5 El usuario advirtió que en generar_informe se usaba lista_empleADOS en lugar de lista_empleados y pidió corregirlo.')
report.add_paragraph('1.6 El usuario señaló que en el diccionario se debía usar empleado["nombre"] en lugar de empleado["nombre_completo"].')
report.add_paragraph('1.7 El usuario confirmó que calcular_neto debe recibir un valor numérico y pidió cambiar el argumento de calcular_neto(empleado) a calcular_neto(salario_bruto).')
report.add_paragraph('1.8 El usuario solicitó finalmente generar un informe Word con todo el procedimiento y luego incluir sus intervenciones en dicho informe.')

report.add_heading('2. Problemas detectados y correcciones', level=2)
report.add_paragraph('2.1 Error de tipo en datos de entrada: El registro de Luis Pérez tenía el campo "horas" escrito como cadena ("150") en lugar de número. Se corrigió a 150.')
report.add_paragraph('2.2 Error lógico en calcular_bruto: La función devolvía h * t + " Bruto", lo que mezclaba tipos numérico y texto. Se cambió a devolver sólo el valor numérico h * t.')
report.add_paragraph('2.3 Nombre de variable incorrecto en calcular_neto: Se usó TASA_DESCUENTO_INCORRECTA en lugar de la constante definida TASA_DESCUENTO. Se ajustó la referencia.')
report.add_paragraph('2.4 Nombre de variable mal escrito en el bucle for: En generar_informe() se intentaba iterar sobre lista_empleADOS en lugar del parámetro lista_empleados. Se corrigió.')
report.add_paragraph('2.5 Nombre de campo incorrecto en el diccionario empleado: El código solicitaba empleado["nombre_completo"] cuando la clave real es "nombre". Se cambió a empleado["nombre"].')
report.add_paragraph('2.6 Argumento incorrecto para calcular_neto: Se pasaba el diccionario empleado en vez de salario_bruto. Se corrigió para pasar salario_bruto.')

report.add_heading('3. Código final corregido', level=2)
code = '''DATOS_EMPLEADOS = [
    {"nombre": "Ana García", "horas": 160, "tarifa": 15.5},
    {"nombre": "Luis Pérez", "horas": 150, "tarifa": 18.0},
    {"nombre": "Marta López", "horas": 165, "tarifa": 12.0},
]

TASA_DESCUENTO = 0.15


def calcular_bruto(h, t):
    """Calcula el salario bruto."""
    return h * t


def calcular_neto(salario_bruto):
    """Calcula el salario neto aplicando el descuento."""
    descuento = salario_bruto * TASA_DESCUENTO
    return salario_bruto - descuento


def generar_informe(lista_empleados):
    """Genera un informe con salario neto para cada empleado."""
    for empleado in lista_empleados:
        nombre = empleado["nombre"]
        horas = empleado["horas"]
        tarifa = empleado["tarifa"]

        salario_bruto = calcular_bruto(horas, tarifa)
        salario_neto = calcular_neto(salario_bruto)

        print(f"Informe de {nombre}: Salario Neto: ${salario_neto:.2f}")


if __name__ == "__main__":
    generar_informe(DATOS_EMPLEADOS)
'''
report.add_paragraph(code)

report.add_heading('4. Verificación de ejecución', level=2)
report.add_paragraph('El script se ejecutó correctamente usando Python 3.14.4 y produjo los siguientes resultados:')
report.add_paragraph('Informe de Ana García: Salario Neto: $2108.00')
report.add_paragraph('Informe de Luis Pérez: Salario Neto: $2295.00')
report.add_paragraph('Informe de Marta López: Salario Neto: $1683.00')

report.add_heading('5. Observaciones finales', level=2)
report.add_paragraph('Se dejó el código con buena estructura de funciones y un bloque principal condicional para permitir su ejecución directa.')

report.save('Informe_Procedimiento_ConChat.docx')
print('Informe generado: Informe_Procedimiento_ConChat.docx')