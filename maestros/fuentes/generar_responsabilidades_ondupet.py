"""Responsabilidades de P2R para dar de alta en DICE, con el responsable de Ondupet.

Sigue el formulario «Nueva responsabilidad» de DICE: código, fase del esqueleto, qué se compromete a hacer (un verbo
con principio y final), qué queda hecho (la prueba, sin decir quién), plazo canónico (vacío = cada empresa pone el
suyo) y notas. El enunciado es de grupo; las dos últimas columnas son la fila de Ondupet: su responsable y la
actividad de su flujo donde se ancla.

Uso: python generar_responsabilidades_ondupet.py [salida.xlsx]
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from generar_intervenciones_ondupet import F, GREY, NAVY, cabecera, celda, titulo

DEM, SOP, NEC = 'Demanda y previsión', 'S&OP y Plan Maestro', 'Necesidades de Fabricación y MRP'
PRO, LIB, SEG = 'Programación', 'Liberación', 'Seguimiento y Control'
NUEVA = 'Nueva tarea'

VP, MJ, MG = 'Victoriano Pérez', 'Manuel Jesús Trinidad', 'Mónica Gordillo'
MC, BA, AN, JB = 'Manuel Castro', 'Bárbara Ayuste', 'Antonio Nogales', 'Juan Manuel Barroso'
FT, JT = 'Fernando Tolosa', 'Jefes de turno'

# (fase, qué se compromete a hacer, qué queda hecho, plazo canónico, notas, responsable en Ondupet, actividad de Ondupet)
RESP = [
    (DEM, 'Cargar la previsión de cada material para el mes en curso y los tres siguientes antes del día de cierre',
     'previsión cargada para todos los materiales activos', 'Día de cierre', '', MJ, 'Introducción Previsiones Sistema'),
    (DEM, 'Cerrar la previsión del mes en el día de cierre', 'previsión del mes cerrada y bloqueada en el sistema',
     'Día de cierre', 'ACC-01', VP, 'Introducción Previsiones Sistema'),
    (DEM, 'Aprobar o rechazar cada cambio de previsión pedido después del cierre',
     'cambio aprobado o rechazado, con su motivo registrado', '2 días laborables', 'ACC-01', VP,
     'Introducción Previsiones Sistema'),
    (DEM, 'Resolver las desviaciones de previsión que detecta el agente',
     'corrección de los meses siguientes aprobada o descartada, con su causa', 'Antes de la reunión de consenso',
     'INT-01 detecta la desviación y propone la corrección', VP, 'Corrección Previsiones Futuros Meses'),
    (DEM, 'Celebrar la reunión de consenso de demanda y cerrar su acta',
     'acta con la previsión acordada, las desviaciones y las decisiones', 'Antes del día de cierre', 'ACC-01', VP,
     'Comprobación de Accuracy Mes en Curso'),
    (DEM, 'Decidir la previsión cuando no hay acuerdo en la reunión de consenso',
     'previsión decidida y comunicada a Comercial y Planificación', 'Antes del día de cierre',
     'Confirmar que en Ondupet lo decide Fernando Tolosa y no Manuel Castro.', FT, NUEVA),
    (DEM, 'Registrar cada agotado y cada pedido rechazado con su motivo',
     'agotado registrado con material, cantidad y motivo', 'El mismo día de la consulta', 'ACC-02', MG, NUEVA),

    (SOP, 'Publicar los temporales de cada familia con la previsión cerrada', 'temporales del mes publicados en el sistema',
     'Día de cierre', 'ACC-05 los calcula', VP, 'Temporales → Reserva de Ciclo Por Familia'),
    (SOP, 'Presentar la carga frente a la capacidad de cada línea con una propuesta de turnos',
     'saturación por línea y propuesta de turnos presentadas en la revisión mensual de capacidad', '',
     'ACC-03 calcula la saturación e INT-02 prepara la propuesta', VP,
     'Plan de Fabricación → Decisión de turnos y balanceo de materiales'),
    (SOP, 'Decidir los turnos y el reparto de carga entre líneas del mes siguiente',
     'plan de turnos del mes aprobado y comunicado a Producción', 'Antes del inicio de mes', 'ACC-04', MC,
     'Plan de Fabricación → Decisión de turnos y balanceo de materiales'),
    (SOP, 'Decidir qué se hace con cada referencia de stock sin rotación: venderla, reprocesarla o depreciarla',
     'cada referencia sin rotación con su decisión tomada', '', 'ACC-07 · ACC-08 calcula los días de stock', MJ, NUEVA),
    (SOP, 'Recalcular el segmento ABC/XYZ y la estrategia de cada material y resolver los que cambian',
     'segmento y estrategia vigentes en el maestro para todos los materiales', 'Trimestral', 'ACC-06', VP, NUEVA),
    (SOP, 'Validar la fecha viable que propone el agente para cada pedido nuevo',
     'fecha viable validada o corregida en el pedido', '1 día laborable desde la entrada del pedido',
     'INT-03 propone la fecha', VP, 'Cartera Pedidos'),
    (SOP, 'Confirmar al cliente la fecha de entrega de cada pedido nuevo',
     'pedido con la fecha solicitada y la fecha confirmada registradas', '1 día laborable desde la validación',
     'ACC-09 · se comunica por O2C', MG, 'Cartera Pedidos'),
    (SOP, 'Vincular cada carga a su pedido con la cantidad pendiente y la fecha confirmada',
     'carga vinculada a su pedido sin superar la cantidad pendiente', 'Antes de la expedición',
     'INT-03 prepara las notas de carga', MG, 'Cartera Pedidos'),
    (SOP, 'Saldar los pedidos que cumplen la regla común de cierre', 'pedidos saldados con aviso en el sistema', '', '',
     MG, 'Cartera Pedidos'),

    (NEC, 'Convertir la propuesta de fabricación de producto terminado en órdenes planificadas',
     'órdenes planificadas creadas para las necesidades del horizonte', '', '', VP, 'Propuesta de Fabricación PT'),
    (NEC, 'Planificar el semielaborado para que esté disponible antes de que arranque la orden que lo consume',
     'orden con su semielaborado disponible al arrancar', 'Antes del arranque de la orden',
     'INT-05 avisa de cada orden que no va a tener su bobina a tiempo y propone el ajuste de extrusión. En Ondupet, '
     '688 h de espera de bobina en 12 meses.', VP,
     'Agrupación de Necesidades y Propuesta de Fabricación ST'),
    (NEC, 'Resolver las faltas de materia prima y auxiliares que escala el agente',
     'falta cubierta con llegada anterior a la orden, u orden replanificada', 'Antes de la liberación de la orden',
     'INT-05', BA, 'MRP Semanal → Faltas de MMPP y auxiliares'),
    (NEC, 'Acordar con el proveedor una solución para las faltas que no se cubren en el plazo normal',
     'fecha de entrega comprometida por el proveedor o alternativa aprobada', '2 días laborables', '', AN,
     'MRP Semanal → Faltas de MMPP y auxiliares'),

    (PRO, 'Publicar el programa semanal de cada línea', 'programa de la semana publicado y congelado en su horizonte',
     'Último día laborable de la semana anterior', 'ACC-12 propone la secuencia', VP,
     'Secuencia Por Línea → Ciclo · Molde · Altura'),
    (PRO, 'Resolver cada urgencia aplicando las reglas de prioridad', 'urgencia aceptada o rechazada, con su impacto registrado',
     'En el día', 'INT-04 calcula el impacto. Las reglas de prioridad están por escribir.', VP, '¿Cambios de última hora?'),
    (PRO, 'Decidir las urgencias en conflicto que escala el agente', 'urgencia decidida y comunicada', 'En el día', 'INT-04',
     MC, 'Recuenciar urgencias y prioridades'),
    (PRO, 'Actualizar los tiempos de ciclo y de cambio de cada línea cuando cambian', 'tiempos actualizados en el maestro',
     '', 'Son la base de ACC-03 y ACC-12.', JB, NUEVA),

    (LIB, 'Confirmar el molde y el material en línea antes de liberar la orden',
     'molde y material confirmados en la orden', 'Antes del arranque de la orden', '', JB,
     '¿Utillaje y Aprovisionamiento a línea Correcto?'),
    (LIB, 'Liberar cada orden a máquina', 'orden liberada en el sistema', 'Antes del arranque de la orden', '', VP,
     'Liberación de la Orden'),

    (SEG, 'Registrar en el parte cada parada y cada cambio con su clase',
     'parte del turno cerrado con paradas y cambios clasificados', 'Al cierre de cada turno',
     'Es el dato de los KPIs de paradas y cambios.', JT, NUEVA),
    (SEG, 'Recuperar los pedidos en riesgo del informe diario', 'pedido reprogramado a tiempo o con nueva fecha calculada',
     'En el día', 'ACC-11', VP, 'Ajustes Planificación y Pedidos'),
    (SEG, 'Avisar al cliente con la nueva fecha antes de que venza la confirmada', 'cliente avisado con la nueva fecha',
     'Antes de la fecha confirmada', 'ACC-11 · se comunica por O2C', MG, 'Ajustes Planificación y Pedidos'),
    (SEG, 'Analizar los atrasos del mes por causa y cerrar una acción para cada causa principal',
     'acción con responsable y fecha para cada causa principal', '', 'ACC-10', VP, '¿Hay Atrasos?'),
]

PROHIBIDOS = ('vigilar', 'monitorizar', 'supervisar')


def construir(salida):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Responsabilidades'
    titulo(ws, 'Responsabilidades de P2R · responsable en Ondupet',
           'Campos en el orden del formulario «Nueva responsabilidad» de DICE. El enunciado es de grupo; las dos últimas '
           'columnas son la fila de Ondupet. El código es provisional: DICE lo asigna al guardar.')
    cabs = ['Código', 'Fase del esqueleto', 'Qué se compromete a hacer', 'Qué queda hecho', 'Plazo canónico', 'Notas',
            'Responsable en Ondupet', 'Actividad de Ondupet']
    cabecera(ws, 4, cabs, [10, 24, 52, 40, 22, 36, 22, 34])
    for i, (fase, que, hecho, plazo, nota, resp, act) in enumerate(RESP):
        assert not any(p in que.lower() for p in PROHIBIDOS), que
        r = 5 + i
        for j, v in enumerate([f'P2R-R{i + 1:02d}', fase, que, hecho, plazo or None, nota or None, resp, act], 1):
            celda(ws, r, j, v, centrada=j == 1, bold=j in (1, 7))
        ws.row_dimensions[r].height = 30 if max(len(que), len(nota)) < 90 else 42
    fin = 4 + len(RESP)

    r = fin + 2
    ws.cell(r, 7, 'Responsabilidades por persona').font = Font(name=F, size=10, bold=True, color=NAVY)
    personas = []
    for x in RESP:
        if x[5] not in personas:
            personas.append(x[5])
    for k, p in enumerate(sorted(personas, key=lambda p: -sum(x[5] == p for x in RESP))):
        celda(ws, r + 1 + k, 7, p)
        celda(ws, r + 1 + k, 8, f'=COUNTIF($G$5:$G${fin},G{r + 1 + k})', centrada=True, bold=True)
    c = ws.cell(fin + 2, 1, '• Plazo canónico vacío: cada empresa pone el suyo en su fila.')
    c.font = Font(name=F, size=9, italic=True, color=GREY)
    c = ws.cell(fin + 3, 1, '• «Nueva tarea»: la actividad no está en el flujo as-is de Ondupet y la crea la intervención '
                            'de la nota.')
    c.font = Font(name=F, size=9, italic=True, color=GREY)
    ws.freeze_panes = 'C5'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(salida)
    return salida


if __name__ == '__main__':
    destino = Path(sys.argv[1]) if len(sys.argv) > 1 else \
        Path(__file__).resolve().parent.parent / 'Responsabilidades_P2R_Ondupet.xlsx'
    print(construir(destino))
