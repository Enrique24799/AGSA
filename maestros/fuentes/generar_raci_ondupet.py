"""Matriz de responsabilidades (RACI) por persona para el to-be de P2R en Ondupet.

El to-be es el flujo de Ondupet después de las 17 intervenciones dadas de alta en DICE (7 de negocio, 5 de software y
5 agentes), con los roles del modelo corporativo de planificación. Las personas, puestos y dedicaciones salen de la
herramienta del modelo (modelo_planificacion/fuentes/datos_actuales.json) y los owners de palanca, de DICE.

Hojas:
- Matriz: actividad del to-be × persona, con quién lo prepara (sistema o agente), la intervención y el hallazgo.
- Por persona: cuántas A, R, C e I tiene cada uno (fórmulas sobre la matriz), qué cambia respecto a hoy y con qué
  agentes y automatizaciones trabaja.
- Intervenciones: responsable propuesto para el campo «Responsable» de cada intervención en DICE.
- Criterios y pendientes.

Uso: python generar_raci_ondupet.py [salida.xlsx]
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

from generar_intervenciones_ondupet import BORDER, F, GREY, NAVY, fill, titulo

AZUL, AZUL_CLARO, BANDA, OK, MAL = '98C9EB', 'E4EEFB', 'EEF1F4', 'E3F3EA', 'FCE4E4'
THIN = Side(style='thin', color=BORDER)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

# ---------------------------------------------------------------- personas (columnas de la matriz)
# (clave, nombre, puesto, roles hoy y dedicación a planificación, papel en el to-be, grupo)
PERSONAS = [
    ('FT', 'Fernando Tolosa', 'Responsable de División', 'S&OP 100 %',
     'S&OP: decide lo que no se acuerda en la reunión de consenso.', 'Ondupet'),
    ('MC', 'Manuel Castro', 'Director de planta', 'Dirección de planta 100 %',
     'Decide turnos y balanceo cada mes y arbitra las urgencias que escala el agente.', 'Ondupet'),
    ('VP', 'Victoriano Pérez', 'Responsable de planificación',
     'Resp. planificación 30 % · demanda y cartera 30 % · programación 30 % · compras 10 %',
     'Planificador de Ondupet: cierra la previsión, hace el plan y la secuencia y aprueba lo que proponen los agentes.',
     'Ondupet'),
    ('MJ', 'Manuel Jesús Trinidad', 'Responsable comercial', 'Comercial 100 %',
     'Owner de P2R-01 y P2R-04: previsión hasta el cierre, stock sin rotación y fecha confirmada al cliente.', 'Ondupet'),
    ('MG', 'Mónica Gordillo', 'Comercial / logística externa', 'Comercial 50 % · logística 30 % · dato maestro 20 %',
     'Alta de materiales, registro de agotados, fechas al cliente y cargas.', 'Ondupet'),
    ('AN', 'Antonio Nogales', 'Responsable de compras', 'Compras 100 %',
     'Proveedores y compras urgentes sobre faltas confirmadas.', 'Ondupet'),
    ('BA', 'Bárbara Ayuste', 'Gestora de compras', 'Compras 50 % · planificación de materiales 50 %',
     'Planificadora de materiales: MRP semanal y faltas con el agente.', 'Ondupet'),
    ('JB', 'Juan Manuel Barroso', 'Responsable de producción', 'Producción 100 %',
     'Dato de capacidad y de cambios, molde y material a línea, y partes de producción fiables.', 'Ondupet'),
    ('JT', 'Jefes de turno', 'Producción', 'Producción 100 %',
     'Ejecutan la secuencia y registran producción, cambios y paradas con su clase.', 'Ondupet'),
    ('ET', 'Enrique Tejada', 'Planificación corporativa', 'Dirección de planificación 100 %',
     'Process owner de P2R: políticas, objetivos y prioridad de desarrollos.', 'Corporativo'),
    ('MR', 'Manuel Rodríguez', 'Responsable de procesos', 'Procesos 100 %',
     'Estándar, procedimiento, formación y auditoría del dato y del cumplimiento.', 'Corporativo'),
    ('SI', 'Sistemas', 'Daniel Leal y equipo', 'Sistemas 100 %',
     'Construye y mantiene las automatizaciones y los agentes.', 'Corporativo'),
]
CLAVES = [p[0] for p in PERSONAS]

# ---------------------------------------------------------------- actividades del to-be
# (#, actividad, frecuencia, lo prepara, intervención, hallazgo, {persona: letra})
FASES = [
    ('Gobierno y dato maestro', [
        ('G.1', 'Fijar las políticas de planificación de Ondupet: día de cierre de la previsión, fecha confirmada, '
                'segmentación y stock objetivo, y reglas de prioridad para urgencias', 'Anual y ante cambios', '—',
         'ACC-01 · ACC-06 · ACC-09', '—',
         dict(ET='A', MR='R', VP='R', MJ='C', MC='C', FT='I', MG='I', BA='I')),
        ('G.2', 'Fijar objetivos y revisar los KPIs: OTIF, precisión y sesgo, días de stock, saturación, cambios y '
                'paradas por falta de material', 'Mensual', 'KPIs automáticos (ACC-03, ACC-08, ACC-11)', '—', 'Todos',
         dict(ET='A', VP='R', MR='C', MC='C', MJ='C', FT='I')),
        ('G.3', 'Documentar el procedimiento to-be, formar al equipo y auditar que se cumple', 'Semestral', '—', '—', '—',
         dict(ET='A', MR='R', VP='C', MC='I', MJ='I')),
        ('G.4', 'Desarrollar, probar y mantener las automatizaciones y los agentes', 'Según plan', '—',
         'ACC-03 · ACC-05 · ACC-08 · ACC-11 · ACC-12 · INT-01 a INT-05', '—',
         dict(ET='A', SI='R', MR='C', VP='C', MC='I')),
        ('G.5', 'Dar de alta los materiales nuevos con la plantilla única: Calidad fija las características y '
                'Planificación la estrategia y el segmento', 'Bajo demanda', 'SAP / GIO', '—', 'HT-01 · HT-13',
         dict(MG='A/R', VP='C', JB='C')),
        ('G.6', 'Recalcular ABC/XYZ y estrategias MTS/MTO y revisar los materiales que cambian de segmento', 'Trimestral',
         'Transacción de ABC de GIO', 'ACC-06', 'HT-01 · HT-13', dict(VP='A/R', MJ='C', MG='I', MR='I')),
        ('G.7', 'Mantener el calendario de turnos y los tiempos de ciclo y de cambio por línea', 'Ante cambios',
         'R2M', '—', 'HT-03 · HT-08', dict(VP='A', JB='R', JT='C', SI='I')),
        ('G.8', 'Auditar el dato maestro: duplicados, fichas incompletas y rutas por defecto', 'Trimestral', 'SAP',
         '—', '—', dict(MR='A', MG='R', VP='C')),
    ]),
    ('Demanda y previsión · P2R-01', [
        ('1.1', 'Cargar y ajustar la previsión por material (mes en curso y tres siguientes) antes del día de cierre',
         'Mensual', 'GIO', 'ACC-01', 'HT-01 · HT-13', dict(MJ='A/R', VP='C', MG='I')),
        ('1.2', 'Cerrar la previsión y congelar el mes en curso; aprobar o rechazar los cambios posteriores con su motivo',
         'Mensual y bajo demanda', 'GIO: bloqueo y registro de cambios', 'ACC-01', 'HT-01 · HT-13',
         dict(VP='A/R', MJ='C', MC='I')),
        ('1.3', 'Aprobar la corrección de los meses siguientes para las familias que se desvían', 'Mensual',
         'INT-01 · el agente detecta la desviación y propone la corrección con su causa', 'INT-01', 'HT-01 · HT-13',
         dict(VP='A/R', MJ='R')),
        ('1.4', 'Reunión de consenso: previsión, desviaciones, temporales y stock fuera de política, con acta',
         'Mensual, antes del cierre', 'Informes de INT-01 y ACC-08', 'ACC-01', 'HT-01 · HT-13',
         dict(VP='A/R', MJ='R', MG='C', MC='I', FT='I')),
        ('1.5', 'Decidir las discrepancias de previsión que no se acuerdan en la reunión de consenso', 'Bajo demanda',
         '—', '—', 'HT-01 · HT-13', dict(FT='A/R', VP='C', MJ='C', MC='I')),
        ('1.6', 'Registrar cada agotado y cada pedido rechazado con su motivo', 'Diaria', 'Registro en el sistema',
         'ACC-02', 'HT-01', dict(VP='A', MG='R', MJ='C')),
        ('1.7', 'Revisar los temporales (reserva de ciclo por familia) con la previsión cerrada', 'Mensual, al cierre',
         'ACC-05 · el sistema los calcula', 'ACC-05', 'HT-03', dict(VP='A/R', MJ='C')),
    ]),
    ('S&OP y Plan Maestro · P2R-02, P2R-01 y P2R-04', [
        ('2.1', 'Revisar la carga frente a la capacidad: % de saturación por línea de extrusión y termoformado',
         'Mensual, al cierre', 'ACC-03 · el sistema lo calcula', 'ACC-03', 'HT-03', dict(VP='A/R', JB='C', MC='I')),
        ('2.2', 'Aprobar la propuesta de reparto de turnos y de carga entre líneas, con su impacto en horas y €',
         'Mensual', 'INT-02 · el agente prepara la propuesta', 'INT-02', 'HT-03', dict(VP='A/R', JB='C')),
        ('2.3', 'Revisión mensual de capacidad: decidir turnos y balanceo', 'Mensual', 'Propuesta de INT-02',
         'ACC-04', 'HT-03', dict(MC='A', VP='R', JB='C', MJ='C', BA='I', FT='I')),
        ('2.4', 'Revisar la cobertura por segmento y el stock sin rotación, y decidir venderlo, reprocesarlo o '
                'depreciarlo', 'Mensual', 'ACC-08 · días de stock calculados por referencia', 'ACC-07 · ACC-08', 'HT-13',
         dict(MJ='A', VP='R', MC='C', JB='C', FT='I')),
        ('2.5', 'Revisar una sola vez al día la cartera, el stock y las cargas, con una sola fuente', 'Diaria', 'GIO', '—',
         'HT-11', dict(VP='A/R', MG='C', MJ='I')),
        ('2.6', 'Revisar la fecha viable y las notas de carga propuestas para cada pedido', 'Diaria',
         'INT-03 · el agente propone fecha y notas de carga', 'INT-03', 'HT-05', dict(VP='A/R', MG='I')),
        ('2.7', 'Confirmar la fecha al cliente y registrar las dos fechas: la solicitada y la confirmada', 'Por pedido',
         'O2C', 'ACC-09', 'HT-05', dict(MJ='A', MG='R', VP='C')),
        ('2.8', 'Vincular las cargas a los pedidos: cantidad no mayor que la pendiente y con la fecha confirmada',
         'Diaria', 'SAP · notas de carga de INT-03', '—', 'HT-11', dict(MG='A/R', VP='C')),
        ('2.9', 'Saldar los pedidos con la regla común: Planificación propone y Comercial valida', 'Semanal', '—', '—',
         'HT-11', dict(MJ='A', VP='R', MG='R')),
    ]),
    ('Necesidades y Aprovisionamiento · P2R-05', [
        ('3.1', 'Revisar la propuesta de fabricación de PT y las necesidades de semielaborado', 'Diaria', 'GIO', '—',
         'HT-01 · HT-06', dict(VP='A/R', BA='C', JB='I')),
        ('3.2', 'Aprobar el ajuste de extrusión que propone el agente para que cada orden del termo tenga su bobina '
                'antes de arrancar', 'Diaria',
         'INT-05 · el agente cruza el programa de los termos con la bobina disponible y la extrusión planificada',
         'INT-05', 'HT-06', dict(VP='A/R', JB='C', JT='I')),
        ('3.3', 'Aprobar la acción ante cada falta de materia prima o auxiliar del MRP', 'Diaria',
         'INT-05 · el agente revisa el MRP y propone la acción', 'INT-05', 'HT-06 · HT-15', dict(VP='A', BA='R', AN='C')),
        ('3.4', 'Lanzar los pedidos de compra, seguir a los proveedores y hacer las compras urgentes por faltas',
         'Continua', 'SAP MM', '—', 'HT-06', dict(AN='A', BA='R', VP='I')),
    ]),
    ('Programación · P2R-06', [
        ('4.1', 'Aprobar el plan semanal y la secuencia por línea: ciclo, molde y altura', 'Semanal',
         'ACC-12 · el sistema propone la secuencia', 'ACC-12', 'HT-08 · HT-12', dict(VP='A/R', JB='C', MJ='I', JT='I')),
        ('4.2', 'Evaluar cada urgencia o cambio de última hora con su impacto y aplicar las reglas de prioridad',
         'Bajo demanda', 'INT-04 · el agente calcula el impacto y propone la decisión', 'INT-04', 'HT-09 · HT-12',
         dict(VP='A/R', MJ='C', MG='C', JB='I')),
        ('4.3', 'Decidir las urgencias en conflicto que escala el agente', 'Bajo demanda', 'Impacto calculado por INT-04',
         'INT-04', 'HT-09', dict(MC='A/R', VP='C', MJ='C')),
    ]),
    ('Liberación', [
        ('5.1', 'Comprobar el molde y el aprovisionamiento a línea antes de liberar', 'Por orden', '—', '—', 'HT-06',
         dict(JB='A', JT='R', VP='I')),
        ('5.2', 'Liberar la orden a máquina', 'Por orden', 'GIO', '—', '—', dict(VP='A/R', JT='I')),
        ('5.3', 'Ejecutar la secuencia y registrar producción, cambios y paradas con su clase', 'Por turno',
         'Partes de producción', '—', 'Dato de HT-06 y HT-08', dict(JB='A', JT='R', VP='I')),
    ]),
    ('Seguimiento y Control · P2R-08', [
        ('6.1', 'Revisar los pedidos y cargas en riesgo de llegar tarde', 'Diaria',
         'ACC-11 · informe automático de pedidos en riesgo', 'ACC-11', 'HT-11 · HT-14', dict(VP='A/R', MG='C', MJ='I')),
        ('6.2', 'Ajustar el plan (adelantar, mover o partir órdenes) para recuperar los pedidos en riesgo',
         'Bajo demanda', 'GIO', '—', 'HT-11', dict(VP='A/R', JB='C', MG='I')),
        ('6.3', 'Avisar al cliente con la nueva fecha antes de que llegue el atraso', 'Bajo demanda', 'O2C', 'ACC-11',
         'HT-11', dict(MJ='A', MG='R', VP='C')),
        ('6.4', 'Clasificar cada atraso por su causa y revisar cada mes las principales, con acción y responsable',
         'Mensual', '—', 'ACC-10', 'HT-11 · HT-14', dict(VP='A/R', MJ='C', JB='C', BA='C', MC='I', ET='I')),
    ]),
]

# ---------------------------------------------------------------- por persona: qué cambia y con qué trabaja
CAMBIA = {
    'FT': 'Nuevo: decide las discrepancias de previsión que no se acuerdan en la reunión de consenso. Recibe cada mes '
          'los KPIs, la decisión de turnos y la del stock sin rotación.',
    'MC': 'Hoy decide por teléfono las prioridades cuando Comercial y Planificación no se ponen de acuerdo. En el to-be '
          'decide turnos y balanceo una vez al mes, con la carga frente a la capacidad, y solo arbitra las urgencias que '
          'escala el agente, con el impacto calculado y las reglas de prioridad.',
    'VP': 'Hoy lo hace casi todo a mano: temporales, revisión de la cartera, secuencia y resecuenciación de urgencias, '
          'reporte diario de cargas atrasadas y faltas con Compras. En el to-be pasa de hacer a aprobar: cierra la '
          'previsión, conduce la reunión de consenso, prepara la revisión de capacidad y aprueba lo que proponen los '
          'agentes. Deja de calcular temporales, de preparar el reporte de atrasos y de resecuenciar a mano.',
    'MJ': 'Hoy carga la previsión cada mes y la cambia a mitad de mes sin avisar, y la reunión de accuracy no genera '
          'acciones. En el to-be ajusta la previsión hasta el día de cierre; después, cada cambio necesita la aprobación '
          'de Planificación. Acuerda la previsión en la reunión de consenso y responde del stock sin rotación y de la '
          'fecha confirmada al cliente.',
    'MG': 'Hoy crea los materiales sin consultar la estrategia, registra los agotados de forma irregular, salda pedidos '
          'sin avisar y revisa la cartera por su cuenta. En el to-be da de alta con la plantilla única, registra cada '
          'día los agotados con su motivo, registra fecha solicitada y confirmada, avisa al cliente con el informe de '
          'pedidos en riesgo y salda con la propuesta semanal de Planificación.',
    'AN': 'Sigue con proveedores y compras, pero las compras urgentes salen de faltas que el agente detecta con tiempo '
          'para reaccionar, no de la revisión semanal.',
    'BA': 'Hoy revisa cada semana con Victoriano las faltas del MRP una a una. En el to-be el agente de faltas revisa '
          'el MRP cada día y propone la acción; ella la ejecuta con los proveedores, y Victoriano solo interviene en las '
          'faltas que afectan al plan.',
    'JB': 'Hoy no participa en la planificación. En el to-be mantiene el calendario de turnos y los tiempos de ciclo y '
          'de cambio por línea, asegura el molde y el material a línea antes de liberar y responde de que los partes '
          'registren cambios y paradas con su clase, porque son el dato de los KPIs.',
    'JT': 'Ejecutan la secuencia aprobada y registran producción, cambios y paradas con la clase correcta (por ejemplo, '
          'espera de bobinas frente a falta de carretillero).',
    'ET': 'Aprueba las políticas y los objetivos de Ondupet y prioriza los desarrollos de software y agentes.',
    'MR': 'Escribe el procedimiento to-be, forma al equipo y audita el dato maestro y el cumplimiento del estándar.',
    'SI': 'Construye y mantiene las 5 automatizaciones y los 5 agentes, con Victoriano como usuario clave.',
}
TRABAJA = {
    'FT': '—',
    'MC': 'ACC-03 (saturación) · INT-02 (propuesta de turnos) · INT-04 (urgencias escaladas)',
    'VP': 'INT-01 · INT-02 · INT-03 · INT-04 · INT-05 · ACC-03 · ACC-05 · ACC-08 · ACC-11 · ACC-12',
    'MJ': 'INT-01 (corrección de la previsión) · ACC-08 (días de stock) · INT-03 (fechas viables)',
    'MG': 'INT-03 (fechas y notas de carga) · ACC-11 (pedidos en riesgo)',
    'AN': 'INT-05 (faltas)',
    'BA': 'INT-05 (faltas de materia prima y auxiliares)',
    'JB': 'ACC-03 (saturación) · ACC-12 (secuencia)',
    'JT': 'ACC-12 (secuencia aprobada)',
    'ET': 'Todas (prioridad de desarrollo)',
    'MR': '—',
    'SI': 'Todas (desarrollo y mantenimiento)',
}

# ---------------------------------------------------------------- intervenciones de DICE: responsable propuesto
PALANCA = {'P2R-01': ('Gestión de coberturas', 'Manuel Jesús Trinidad'),
           'P2R-02': ('Plan de capacidad', 'Victoriano Pérez'),
           'P2R-04': ('Promesa de fecha mediante CTP', 'Manuel Jesús Trinidad'),
           'P2R-05': ('Análisis de las excepciones', 'Victoriano Pérez'),
           'P2R-06': ('Programación estable y optimizada', 'Victoriano Pérez'),
           'P2R-08': ('Control del servicio', 'Victoriano Pérez')}
SIS = 'Daniel Leal (Sistemas)'
# (código, nombre, tipo, palanca, responsable, lo ejecutan, se consulta a, actividades del to-be, nota)
INTERV = [
    ('ACC-01', 'Calendario de previsión con día de cierre', 'Negocio', 'P2R-01', 'Manuel Jesús Trinidad',
     'Victoriano Pérez', 'Manuel Rodríguez · Manuel Castro', '1.1 · 1.2 · 1.4',
     'Lo lidera Comercial para que el compromiso de cerrar la previsión sea suyo.'),
    ('ACC-02', 'Registro diario de agotados', 'Negocio', 'P2R-01', 'Victoriano Pérez', 'Mónica Gordillo',
     'Manuel Jesús Trinidad', '1.6', 'Planificación define qué es un agotado; Comercial lo registra.'),
    ('ACC-06', 'Definir criterios ABC / estrategia', 'Negocio', 'P2R-01', 'Manuel Rodríguez', 'Victoriano Pérez',
     'Manuel Jesús Trinidad · Enrique Tejada', 'G.1 · G.6', 'El criterio es común a todas las plantas.'),
    ('ACC-07', 'Definir acciones para el stock sin rotación', 'Negocio', 'P2R-01', 'Manuel Jesús Trinidad',
     'Victoriano Pérez', 'Manuel Castro · Juan Manuel Barroso', '2.4', ''),
    ('ACC-08', 'Cálculo automático de días de stock', 'Software', 'P2R-01', SIS, 'Sistemas',
     'Victoriano Pérez (usuario clave)', '2.4', ''),
    ('INT-01', 'Análisis de las desviaciones de la demanda', 'Agente', 'P2R-01', 'Victoriano Pérez', 'Sistemas',
     'Manuel Jesús Trinidad', '1.3 · 1.4', 'Victoriano valida lo que propone el agente; Sistemas lo construye.'),
    ('ACC-03', 'Cálculo de % de saturación', 'Software', 'P2R-02', SIS, 'Sistemas',
     'Victoriano Pérez (usuario clave) · Juan Manuel Barroso', '2.1', 'Necesita el calendario y los tiempos de ciclo (G.7).'),
    ('ACC-04', 'Revisión mensual de la capacidad de la planta', 'Negocio', 'P2R-02', 'Victoriano Pérez',
     'Victoriano Pérez', 'Manuel Castro · Juan Manuel Barroso', '2.3', 'Decide Manuel Castro; Victoriano la prepara.'),
    ('ACC-05', 'Cálculo automático de temporales', 'Software', 'P2R-02', SIS, 'Sistemas',
     'Victoriano Pérez (usuario clave)', '1.7', ''),
    ('INT-02', 'Propuestas de balanceo', 'Agente', 'P2R-02', 'Victoriano Pérez', 'Sistemas',
     'Manuel Castro · Juan Manuel Barroso', '2.2 · 2.3', ''),
    ('ACC-09', 'Definir política de fecha confirmada', 'Negocio', 'P2R-04', 'Manuel Jesús Trinidad',
     'Victoriano Pérez · Mónica Gordillo', 'Manuel Rodríguez', 'G.1 · 2.7', ''),
    ('INT-03', 'Propuesta de fechas de entrega viables para los pedidos y notas de carga', 'Agente', 'P2R-04',
     'Manuel Jesús Trinidad', 'Sistemas', 'Victoriano Pérez · Mónica Gordillo', '2.6 · 2.7 · 2.8', ''),
    ('INT-05', 'Análisis de faltas de materia prima, auxiliares y bobina (nombre como en DICE)', 'Agente', 'P2R-05',
     'Victoriano Pérez', 'Sistemas', 'Bárbara Ayuste · Antonio Nogales · Juan Manuel Barroso', '3.2 · 3.3 · 3.4',
     'Victoriano aprueba lo de bobina, que es la mayor parte de las paradas; Bárbara, lo de materia prima y auxiliares.'),
    ('ACC-12', 'Secuenciación optimizada (nombre como en DICE)', 'Software', 'P2R-06', SIS, 'Sistemas',
     'Victoriano Pérez (usuario clave) · Juan Manuel Barroso', '4.1', 'Necesita los tiempos de cambio por línea (G.7).'),
    ('INT-04', 'Determinación de urgencias', 'Agente', 'P2R-06', 'Victoriano Pérez', 'Sistemas',
     'Manuel Castro · Manuel Jesús Trinidad', '4.2 · 4.3', 'Necesita reglas de prioridad escritas (G.1).'),
    ('ACC-10', 'Análisis de atrasos de entregas', 'Negocio', 'P2R-08', 'Victoriano Pérez', 'Victoriano Pérez',
     'Manuel Jesús Trinidad · Juan Manuel Barroso · Bárbara Ayuste', '6.4', ''),
    ('ACC-11', 'Informe automático de pedidos / cargas en riesgo', 'Software', 'P2R-08', SIS, 'Sistemas',
     'Victoriano Pérez · Mónica Gordillo (usuarios clave)', '6.1 · 6.3', 'Sustituye al reporte diario de cargas atrasadas.'),
]

HALLAZGOS = [
    ('HT-01', 'Roturas de stock (PT)', 'INF-10'), ('HT-03', 'Optimización carga capacidad', 'INF-11'),
    ('HT-05', 'Fechas de entrega poco realistas', 'OPP-02'), ('HT-06', 'Optimización gestión faltas', 'INF-17'),
    ('HT-08', 'Optimización secuenciación', 'INF-12'), ('HT-09', 'Optimización urgencias secuenciación', 'INF-14'),
    ('HT-11', 'Optimización servicio', 'OPP-03'), ('HT-12', 'Secuenciación manual', 'INF-18'),
    ('HT-13', 'Sobrecobertura de stock', 'INF-13'), ('HT-14', 'Gestión manual servicio', 'INF-15'),
    ('HT-15', 'Gestión manual faltas', 'INF-19'),
]

PENDIENTES = [
    ('Victoriano concentra el to-be',
     'Responde (A) o hace (R) la mayoría de actividades. Con los agentes deja de hacer y pasa a aprobar, pero sigue '
     'sin suplente: si falta, se para la planificación. Propuesta: nombrar suplente para el cierre de la previsión, la '
     'secuencia y las urgencias, y pasar a Bárbara todo lo de materiales.'),
    ('Reglas de prioridad y zona congelada',
     'INT-04 aplica unas reglas de prioridad que todavía no existen, y en DICE no hay ninguna intervención de negocio que '
     'las defina. Propuesta: dar de alta en P2R-06 una intervención de negocio «Reglas de prioridad y zona congelada», '
     'con Manuel Castro como responsable.'),
    ('Dato de capacidad y de cambios',
     'ACC-03 y ACC-12 necesitan el calendario y los tiempos de ciclo y de cambio por línea (G.7), y ninguna intervención '
     'los levanta. Propuesta: una intervención de negocio en P2R-02 con Juan Manuel Barroso como responsable.'),
    ('Papel de Fernando Tolosa',
     'En la herramienta del modelo figura como S&OP. Aquí decide las discrepancias de previsión (1.5). Confirmar que es '
     'él y no Manuel Castro.'),
    ('Calidad',
     'Fija las características técnicas en el alta de material (G.5), pero no hay una persona de Calidad en el censo. '
     'Añadirla si debe figurar.'),
    ('Nombres de ACC-12 e INT-05',
     'No los tengo como están en DICE: aquí van con un nombre descriptivo. Cámbialos por los de la aplicación.'),
    ('Dependencia de Planificación',
     'En el modelo corporativo, el responsable de planificación de planta depende de corporativo y funcionalmente de la '
     'dirección de planta (opción A, pendiente de decisión). La matriz vale con cualquiera de las dos opciones.'),
]


# ---------------------------------------------------------------- utilidades
def c(ws, r, j, v, centrada=False, bold=False, color=NAVY, size=10, italic=False, relleno=None):
    cell = ws.cell(r, j, v)
    cell.font = Font(name=F, size=size, bold=bold, color=color, italic=italic)
    cell.alignment = CENTER if centrada else WRAP
    cell.border = BOX
    if relleno:
        cell.fill = fill(relleno)
    return cell


def cab(ws, fila, col, textos, anchos=None):
    for j, t in enumerate(textos):
        cell = c(ws, fila, col + j, t, centrada=True, bold=True, color='FFFFFF', relleno=NAVY)
        if anchos:
            ws.column_dimensions[get_column_letter(col + j)].width = anchos[j]
    return cell


def formato_raci(ws, rango):
    ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=['"A"'], fill=fill(NAVY),
                                                    font=Font(name=F, bold=True, color='FFFFFF')))
    ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=['"A/R"'], fill=fill(NAVY),
                                                    font=Font(name=F, bold=True, color='FFFFFF')))
    ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=['"R"'], fill=fill(AZUL),
                                                    font=Font(name=F, bold=True, color=NAVY)))
    ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=['"C"'], fill=fill(AZUL_CLARO),
                                                    font=Font(name=F, color=NAVY)))
    ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=['"I"'],
                                                    font=Font(name=F, color=GREY)))


# ---------------------------------------------------------------- hojas
def hoja_matriz(wb):
    ws = wb.active
    ws.title = 'Matriz'
    titulo(ws, 'Matriz de responsabilidades to-be · P2R × Ondupet',
           'Flujo de Ondupet después de las 17 intervenciones de DICE. Una A por fila: quien responde del resultado. '
           'Las celdas de personas son editables (lista A, R, C, I, A/R) y la columna Control avisa si falta la A o la R.')
    ws['A3'] = ('A = responde del resultado y decide · R = lo hace · A/R = lo hace y responde · '
                'C = se le consulta antes · I = se le informa después')
    ws['A3'].font = Font(name=F, size=9, color=NAVY)

    col0 = 7  # primera columna de personas
    fijas = ['#', 'Actividad del to-be', 'Frecuencia', 'Lo prepara (sistema o agente)', 'Intervención DICE', 'Hallazgo']
    anchos = [6, 52, 15, 30, 20, 14]
    # grupo de personas
    grupos = {}
    for k, p in enumerate(PERSONAS):
        grupos.setdefault(p[5], []).append(col0 + k)
    for g, cols in grupos.items():
        ws.merge_cells(start_row=4, start_column=cols[0], end_row=4, end_column=cols[-1])
        c(ws, 4, cols[0], g, centrada=True, bold=True, color=NAVY, relleno=AZUL)
        for j in cols[1:]:
            ws.cell(4, j).border = BOX
    cab(ws, 5, 1, fijas, anchos)
    for k, p in enumerate(PERSONAS):
        cell = c(ws, 5, col0 + k, f'{p[1]}\n{p[2]}', centrada=True, bold=True, color='FFFFFF', relleno=NAVY, size=9)
        ws.column_dimensions[get_column_letter(col0 + k)].width = 13.5
    ccontrol = col0 + len(PERSONAS)
    cab(ws, 5, ccontrol, ['Control'], [11])
    ws.row_dimensions[5].height = 64

    pc, uc = get_column_letter(col0), get_column_letter(ccontrol - 1)
    dv = DataValidation(type='list', formula1='"A,R,A/R,C,I"', allow_blank=True)
    ws.add_data_validation(dv)
    fila = 6
    filas_act = []
    for fase, acts in FASES:
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=ccontrol)
        c(ws, fila, 1, fase, bold=True, relleno=BANDA)
        for j in range(2, ccontrol + 1):
            ws.cell(fila, j).border = BOX
            ws.cell(fila, j).fill = fill(BANDA)
        ws.row_dimensions[fila].height = 18
        fila += 1
        for num, act, frec, prep, interv, hall, raci in acts:
            assert set(raci) <= set(CLAVES), (num, set(raci) - set(CLAVES))
            c(ws, fila, 1, num, centrada=True, bold=True)
            c(ws, fila, 2, act)
            c(ws, fila, 3, frec, size=9)
            c(ws, fila, 4, prep, size=9)
            c(ws, fila, 5, interv, size=9)
            c(ws, fila, 6, hall, size=9)
            for k, clave in enumerate(CLAVES):
                c(ws, fila, col0 + k, raci.get(clave), centrada=True, bold=True)
            dv.add(f'{pc}{fila}:{uc}{fila}')
            rg = f'{pc}{fila}:{uc}{fila}'
            c(ws, fila, ccontrol,
              f'=IF(COUNTIF({rg},"A")+COUNTIF({rg},"A/R")<>1,"Una A",'
              f'IF(COUNTIF({rg},"R")+COUNTIF({rg},"A/R")=0,"Falta R","✓"))', centrada=True, bold=True)
            ws.row_dimensions[fila].height = max(30, 13 * (len(act) // 48 + 1) + 4)
            filas_act.append(fila)
            fila += 1
    primera, ultima = filas_act[0], filas_act[-1]
    formato_raci(ws, f'{pc}{primera}:{uc}{ultima}')
    cc = get_column_letter(ccontrol)
    ws.conditional_formatting.add(f'{cc}{primera}:{cc}{ultima}',
                                  CellIsRule(operator='equal', formula=['"✓"'], fill=fill(OK)))
    ws.conditional_formatting.add(f'{cc}{primera}:{cc}{ultima}',
                                  CellIsRule(operator='notEqual', formula=['"✓"'], fill=fill(MAL)))

    # totales por persona
    fila += 1
    for etiqueta, crit in (('Responde de (A y A/R)', ('A', 'A/R')), ('Hace (R y A/R)', ('R', 'A/R')),
                           ('Se le consulta (C)', ('C',)), ('Se le informa (I)', ('I',))):
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=col0 - 1)
        c(ws, fila, 1, etiqueta, bold=True)
        for j in range(2, col0):
            ws.cell(fila, j).border = BOX
        for k in range(len(PERSONAS)):
            col = get_column_letter(col0 + k)
            rg = f'{col}{primera}:{col}{ultima}'
            c(ws, fila, col0 + k, '=' + '+'.join(f'COUNTIF({rg},"{x}")' for x in crit), centrada=True, bold=True)
        fila += 1
    ws.freeze_panes = f"{get_column_letter(col0)}6"
    ws.sheet_view.zoomScale = 90
    ws.print_title_rows = '4:5'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return primera, ultima, col0


def hoja_personas(wb, primera, ultima, col0):
    ws = wb.create_sheet('Por persona')
    titulo(ws, 'Responsabilidades por persona · to-be de Ondupet',
           'Los recuentos y las listas salen de la hoja Matriz: si cambias una letra allí, se actualizan aquí.')
    cabs = ['Persona', 'Puesto', 'Roles hoy (dedicación a planificación)', 'Papel en el to-be', 'A', 'R', 'C', 'I',
            'Responde de (A)', 'Hace (R)', 'Qué cambia respecto a hoy', 'Con qué agentes y automatizaciones trabaja']
    cab(ws, 4, 1, cabs, [20, 22, 26, 34, 5, 5, 5, 5, 46, 46, 58, 30])
    rng_num = f'Matriz!$A${primera}:$A${ultima}'
    rng_act = f'Matriz!$B${primera}:$B${ultima}'
    for i, (clave, nombre, puesto, hoy, papel, _) in enumerate(PERSONAS):
        r = 5 + i
        col = get_column_letter(col0 + CLAVES.index(clave))
        rg = f'Matriz!${col}${primera}:${col}${ultima}'
        c(ws, r, 1, nombre, bold=True)
        c(ws, r, 2, puesto)
        c(ws, r, 3, hoy, size=9)
        c(ws, r, 4, papel, size=9)
        for j, crit in enumerate((('A', 'A/R'), ('R', 'A/R'), ('C',), ('I',))):
            c(ws, r, 5 + j, '=' + '+'.join(f'COUNTIF({rg},"{x}")' for x in crit), centrada=True, bold=True)
        for j, crit in ((9, ('A', 'A/R')), (10, ('R', 'A/R'))):
            cond = '+'.join(f'({rg}="{x}")' for x in crit)
            ref = f'{get_column_letter(j)}{r}'
            ws[ref] = ArrayFormula(ref, f'=_xlfn.TEXTJOIN(CHAR(10),TRUE,IF({cond},{rng_num}&"  "&{rng_act},""))')
            ws[ref].font = Font(name=F, size=9, color=NAVY)
            ws[ref].alignment = WRAP
            ws[ref].border = BOX
        c(ws, r, 11, CAMBIA[clave], size=9)
        c(ws, r, 12, TRABAJA[clave], size=9)
        # alto de fila según la lista más larga (con los datos de partida)
        n = max(sum(1 for _, acts in FASES for a in acts if a[6].get(clave) in crit and True)
                for crit in (('A', 'A/R'), ('R', 'A/R')))
        lineas = max(n * 2, len(CAMBIA[clave]) // 60 + 2, 3)
        ws.row_dimensions[r].height = min(409, 12 * lineas + 6)
    ws.freeze_panes = 'B5'
    ws.sheet_view.zoomScale = 90


def hoja_intervenciones(wb):
    ws = wb.create_sheet('Intervenciones')
    titulo(ws, 'Responsable de cada intervención · P2R × Ondupet',
           'Para rellenar el campo «Responsable» de las 17 intervenciones en DICE. El responsable lleva la intervención '
           'hasta que funciona; en las de software es Sistemas, con la persona de planta como usuario clave.')
    cabs = ['Código', 'Intervención', 'Tipo', 'Palanca', 'Owner de la palanca', 'Responsable propuesto',
            'La ejecutan', 'Se consulta a', 'Actividades del to-be (Matriz)', 'Nota']
    cab(ws, 4, 1, cabs, [9, 40, 10, 30, 22, 24, 24, 34, 16, 44])
    colores = {'Negocio': 'EEF1F4', 'Software': 'E3F3EA', 'Agente': 'EEE9FB'}
    for i, (cod, nom, tipo, pal, resp, ejec, cons, acts, nota) in enumerate(INTERV):
        r = 5 + i
        nombre_pal, owner = PALANCA[pal]
        vals = [cod, nom, tipo, f'{pal} · {nombre_pal}', owner, resp, ejec, cons, acts, nota]
        for j, v in enumerate(vals, 1):
            c(ws, r, j, v, centrada=j in (1, 3, 9), bold=j in (1, 6), size=10 if j in (1, 2, 6) else 9,
              relleno=colores[tipo] if j == 3 else None)
        ws.row_dimensions[r].height = 30
    r = 5 + len(INTERV) + 1
    ws.cell(r, 1, 'Responsables propuestos').font = Font(name=F, size=10, bold=True, color=NAVY)
    cab(ws, r + 1, 2, ['Persona', 'Nº'])
    personas = sorted({x[4] for x in INTERV})
    for k, p in enumerate(personas):
        c(ws, r + 2 + k, 2, p)
        c(ws, r + 2 + k, 3, f'=COUNTIF($F$5:$F${4 + len(INTERV)},B{r + 2 + k})', centrada=True, bold=True)
    ws.freeze_panes = 'C5'


def hoja_criterios(wb):
    ws = wb.create_sheet('Criterios y pendientes')
    titulo(ws, 'Criterios y pendientes', 'Cómo se ha construido la matriz y qué falta decidir.')
    ws.column_dimensions['A'].width = 34
    ws.column_dimensions['B'].width = 110
    r = 4
    criterios = [
        ('To-be', 'El flujo de Ondupet en DICE (Demanda y previsión, S&OP y Plan Maestro, Necesidades y '
                  'Aprovisionamiento, Programación, Liberación y Seguimiento y Control) después de las 17 intervenciones, '
                  'más las actividades de gobierno y dato maestro que lo sostienen.'),
        ('Roles', 'Los del modelo corporativo de planificación (responsable de planificación de planta, demanda y '
                  'cartera, programación, materiales, dato maestro, comercial, logística y producción), asignados a las '
                  'personas que hoy los cubren en Ondupet según la herramienta del modelo.'),
        ('Una A por fila', 'Quien responde del resultado tiene autoridad sobre quien lo hace. Cuando lo hace y responde '
                           'la misma persona, A/R.'),
        ('Agentes y automatizaciones', 'No figuran como personas: van en «Lo prepara». La persona que aprueba lo que '
                                       'propone el agente es la R (o A/R).'),
        ('Owners de palanca', 'Los de DICE: P2R-01 y P2R-04, Manuel Jesús Trinidad; P2R-02, P2R-05, P2R-06 y P2R-08, '
                              'Victoriano Pérez.'),
    ]
    ws.cell(r, 1, 'Criterios').font = Font(name=F, size=11, bold=True, color=NAVY)
    r += 1
    for k, v in criterios:
        c(ws, r, 1, k, bold=True)
        c(ws, r, 2, v)
        ws.row_dimensions[r].height = 15 * (len(v) // 105 + 1) + 4
        r += 1
    r += 1
    ws.cell(r, 1, 'Pendiente de decidir').font = Font(name=F, size=11, bold=True, color=NAVY)
    r += 1
    for k, v in PENDIENTES:
        c(ws, r, 1, k, bold=True, relleno='FFF4C2')
        c(ws, r, 2, v)
        ws.row_dimensions[r].height = 15 * (len(v) // 105 + 1) + 4
        r += 1
    r += 1
    ws.cell(r, 1, 'Hallazgos de Ondupet (catálogo del 19/11)').font = Font(name=F, size=11, bold=True, color=NAVY)
    r += 1
    for cod, nom, hid in HALLAZGOS:
        c(ws, r, 1, f'{cod} · {hid}', bold=True)
        c(ws, r, 2, nom)
        r += 1


def construir(salida):
    wb = Workbook()
    primera, ultima, col0 = hoja_matriz(wb)
    hoja_personas(wb, primera, ultima, col0)
    hoja_intervenciones(wb)
    hoja_criterios(wb)
    for ws in wb.worksheets[1:]:
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    # comprobaciones: una A y al menos una R por actividad
    for _, acts in FASES:
        for a in acts:
            letras = list(a[6].values())
            assert sum(x in ('A', 'A/R') for x in letras) == 1, a[0]
            assert any(x in ('R', 'A/R') for x in letras), a[0]
    wb.save(salida)
    return salida


if __name__ == '__main__':
    destino = Path(sys.argv[1]) if len(sys.argv) > 1 else \
        Path(__file__).resolve().parent.parent / 'Matriz_Responsabilidades_Ondupet.xlsx'
    print(construir(destino))
