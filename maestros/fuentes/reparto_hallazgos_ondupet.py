#!/usr/bin/env python3
"""Hoja «Reparto hallazgos» del libro de coste de los KPIs de P2R de Ondupet.

Reparte el coste de cada KPI entre los hallazgos que lo causan con un % editable, para que cada euro cuente una sola
vez, y suma el coste de cada hallazgo. También enlaza la columna de hallazgos de la hoja Resumen con este reparto.

Se usa desde generar_costes_kpis_ondupet.py o sobre un libro ya existente (por ejemplo, el que ha editado el usuario):
    python3 reparto_hallazgos_ondupet.py <libro.xlsx> <salida.xlsx>
Solo añade esta hoja y cambia la columna I de Resumen; el resto del libro queda como está.
"""
import sys

from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

from generar_costes_kpis_ondupet import (AMARILLO, BOX, EUR, F, GRIS, NAVY, PCT, cabecera, celda, criterio, fill,
                                         subtitulo, titulo)

HOJA = 'Reparto hallazgos'
OK, MAL = 'E3F3EA', 'FCE4E4'

# hallazgos de Ondupet que reciben coste de estos KPIs (catálogo de DICE del 19/11) y destino «fuera de P2R»
HALLAZGOS = [
    ('HT-01', 'Roturas de stock', 'Oportunidad'),
    ('HT-03', 'Optimización carga capacidad', 'Ineficiencia · Transformación'),
    ('HT-05', 'Fechas de entrega poco realistas', 'Oportunidad'),
    ('HT-06', 'Optimización gestión faltas', 'Ineficiencia · Fuga de P&L'),
    ('HT-08', 'Optimización secuenciación', 'Ineficiencia · Transformación'),
    ('HT-09', 'Optimización urgencias secuenciación', 'Ineficiencia · Transformación'),
    ('HT-11', 'Optimización servicio', 'Oportunidad'),
    ('HT-13', 'Sobrecobertura de stock', 'Ineficiencia · Circulante'),
    ('Fuera de P2R', 'No es de planificación', '—'),
]

# (KPI, celda con su coste, fila de Resumen, [(hallazgo, %, por qué)]) en el orden de Resumen
REPARTO = [
    ('Paradas por falta de material', 'ParadasCoste', 5, [
        ('HT-06', 0.67, 'Bobinas (688 h): en el 72 % de las esperas la extrusora estaba disponible y lo que falla es la '
                        'cobertura de bobina frente al plan del termo. Más cajas, ABS y carretillero (100 h): falta de '
                        'material o de aprovisionamiento a línea.'),
        ('HT-08', 0.14, 'Bobinas: el 15 % de las esperas cae dentro de un cambio o con la extrusora cambiando de pedido '
                        '(secuencias de extrusión y termo sin sincronizar). Más el 25 % de la espera de cambio por falta '
                        'de personal, que se evita escalonando los cambios.'),
        ('HT-03', 0.09, 'El 75 % de la espera de cambio por falta de personal (104 h): el cuello es el número de '
                        'maquinistas por turno.'),
        ('Fuera de P2R', 0.10, 'Bobinas: el 13 % de las esperas se debe a averías o fallos de la extrusora.'),
    ]),
    ('Cambios', 'CambiosCoste', 6, [
        ('HT-08', 0.65, 'Comparando la secuencia ejecutada con el plan de cada viernes, la mayoría de los cambios ya '
                        'estaba en el plan: lo que falla es que la secuencia no está optimizada.'),
        ('HT-09', 0.35, 'Cambios por urgencias y por volver a la secuencia después de una urgencia (estimación entre el '
                        '20 % y el 48 %).'),
    ]),
    ('Días de stock', 'StockCoste', 7, [
        ('HT-13', 1.0, 'Exceso sobre la cobertura objetivo: es la sobrecobertura. HT-04 ya no está en el catálogo.'),
    ]),
    ('Agotados · rotura de stock', 'Agot0E', 8, [
        ('HT-01', 1.0, 'MTS sin stock: rotura de producto terminado.'),
    ]),
    ('Agotados · falta de capacidad', 'Agot1E', 9, [
        ('HT-03', 1.0, 'MTO que no se sirve en plazo por capacidad (criterio acordado). Si una parte es plazo mal '
                       'ofrecido, pásale un % a HT-05.'),
    ]),
    ('Agotados · falta de materia prima', 'Agot2E', 10, [
        ('HT-06', 1.0, 'Falta de ABS.'),
    ]),
    ('Agotados · fallo en la entrega', 'Agot3E', 11, [
        ('HT-11', 1.0, 'Se falló una entrega comprometida: seguimiento del servicio.'),
    ]),
    ('Servicio · venta futura perdida', 'ServCoste', 12, [
        ('HT-11', 0.604, 'Kg servidos tarde aunque había stock y plazo: falló el seguimiento del pedido.'),
        ('HT-01', 0.285, 'Kg de MTS servidos tarde porque no había stock el día antes de la fecha.'),
        ('HT-05', 0.111, 'Kg servidos tarde porque se comprometió un plazo menor que el realizable (5 días en MTS y 21 '
                         'en MTO).'),
        ('HT-09', 0.0, 'Pedidos desplazados por urgencias. No hay dato para separarlos: súbelo si quieres reconocer ese '
                       'efecto y baja HT-11.'),
    ]),
]


def hoja_reparto(wb):
    if HOJA in wb.sheetnames:
        del wb[HOJA]
    ws = wb.create_sheet(HOJA, 1)
    titulo(ws, 'Reparto del coste de los KPIs entre hallazgos · Ondupet',
           'Cambia los % amarillos y el coste de cada hallazgo se recalcula. Cada KPI tiene que sumar 100 % (columna '
           'Control). El hallazgo de cada fila también se puede cambiar con la lista.')
    criterio(ws, 3, 8,
             'Para qué: varios hallazgos comparten KPI, así que el coste de cada KPI (hoja Resumen) se reparte entre los '
             'que lo causan para que cada euro cuente una sola vez. Los % de partida son una propuesta que sale del '
             'análisis de las paradas de bobina, de la secuencia ejecutada frente al plan de cada viernes y de la causa de '
             'los kg servidos tarde.\n'
             'Los hallazgos de esfuerzo (HT-12, HT-14 y HT-15) no se valoran con estos KPIs: su valor son las horas de '
             'personas que liberan los agentes (la capacidad que calcula DICE).', 54)

    # ---- tabla de hallazgos (derecha): la usan la lista y el nombre de la izquierda
    hc = 10
    subtitulo(ws, 5, 'Coste por hallazgo', col=hc)
    cabecera(ws, 6, hc, ['Hallazgo', 'Nombre', 'Familia · naturaleza', 'Coste (€/año)', '% del total'],
             [12, 32, 26, 14, 10])
    h0 = 7
    h1 = h0 + len(HALLAZGOS) - 1

    # ---- reparto por KPI (izquierda)
    subtitulo(ws, 5, 'Reparto por KPI')
    cabecera(ws, 6, 1, ['KPI', 'Coste del KPI (€/año)', 'Hallazgo', 'Nombre del hallazgo', '% asignado',
                        'Coste asignado (€/año)', 'Por qué este %', 'Control'], [27, 14, 12, 30, 10, 15, 64, 10])
    dv = DataValidation(type='list', formula1=f'=${chr(64 + hc)}${h0}:${chr(64 + hc)}${h1}', allow_blank=False)
    ws.add_data_validation(dv)
    r = 7
    bloques = []
    for kpi, ref, _, filas in REPARTO:
        a, b = r, r + len(filas) - 1
        for k, (ht, pct, porque) in enumerate(filas):
            fila = a + k
            celda(ws, fila, 1, kpi if k == 0 else None, bold=True, wrap=True)
            celda(ws, fila, 2, f'={ref}' if k == 0 else None, EUR, bold=True)
            celda(ws, fila, 3, ht, centro=True, entrada=True)
            dv.add(f'C{fila}')
            celda(ws, fila, 4, f'=IFERROR(VLOOKUP(C{fila},$J${h0}:$K${h1},2,FALSE),"")', wrap=True)
            celda(ws, fila, 5, pct, PCT, centro=True, entrada=True)
            celda(ws, fila, 6, f'=$B${a}*E{fila}', EUR)
            celda(ws, fila, 7, porque, wrap=True)
            celda(ws, fila, 8, None, centro=True, bold=True)
            ws.row_dimensions[fila].height = max(24, 12 * (len(porque) // 95 + 1) + 6)
        if b > a:
            for col in (1, 2, 8):
                ws.merge_cells(start_row=a, start_column=col, end_row=b, end_column=col)
        for col in (1, 2, 8):
            ws.cell(a, col).alignment = Alignment(vertical='center', horizontal='center' if col != 1 else None,
                                                  wrap_text=True)
        ws.cell(a, 8).value = (f'=IF(ABS(SUM(E{a}:E{b})-1)<0.0001,"✓","Suma "&TEXT(SUM(E{a}:E{b}),"0%"))')
        bloques.append((a, b))
        r = b + 1
    ult = r - 1
    celda(ws, r, 1, 'Total', bold=True)
    celda(ws, r, 2, f'=SUM(B7:B{ult})', EUR, bold=True)
    celda(ws, r, 6, f'=SUM(F7:F{ult})', EUR, bold=True)
    celda(ws, r, 7, f'=IF(ABS(B{r}-F{r})<1,"Repartido todo el coste",'
                    f'"Falta por repartir: "&TEXT(B{r}-F{r},"#,##0")&" €")', bold=True)
    fila_total = r
    ws.conditional_formatting.add(f'H7:H{ult}', CellIsRule(operator='equal', formula=['"✓"'], fill=fill(OK)))
    ws.conditional_formatting.add(f'H7:H{ult}', CellIsRule(operator='notEqual', formula=['"✓"'], fill=fill(MAL)))

    # ---- coste por hallazgo
    for i, (ht, nom, fam) in enumerate(HALLAZGOS):
        fila = h0 + i
        celda(ws, fila, hc, ht, bold=True, centro=True)
        celda(ws, fila, hc + 1, nom, wrap=True)
        celda(ws, fila, hc + 2, fam, wrap=True)
        celda(ws, fila, hc + 3, f'=SUMIF($C$7:$C${ult},J{fila},$F$7:$F${ult})', EUR, bold=True)
        celda(ws, fila, hc + 4, f'=IF($M${h1 + 1}=0,0,M{fila}/$M${h1 + 1})', PCT, centro=True)
    celda(ws, h1 + 1, hc, 'Total', bold=True)
    celda(ws, h1 + 1, hc + 3, f'=SUM(M{h0}:M{h1})', EUR, bold=True)
    celda(ws, h1 + 1, hc + 4, f'=SUM(N{h0}:N{h1})', PCT, centro=True)
    notas = ['Sin coste de estos KPIs: HT-12 Secuenciación manual, HT-14 Gestión manual servicio y HT-15 Gestión '
             'manual faltas (esfuerzo).',
             'El total coincide con el de Resumen cuando todos los KPIs suman 100 %.']
    for i, n in enumerate(notas):
        c = ws.cell(h1 + 3 + i, hc, '• ' + n)
        c.font = Font(name=F, size=9, italic=True, color=GRIS)
    ws.freeze_panes = 'A7'
    ws.sheet_view.zoomScale = 90
    return bloques, fila_total


def enlazar_resumen(wb, bloques):
    """Columna I de Resumen: los hallazgos y % de cada KPI, leídos de la hoja de reparto."""
    ws = wb['Resumen']
    ws['I4'] = 'Reparto entre hallazgos (hoja Reparto hallazgos)'
    h = f"'{HOJA}'!"
    for (_, _, fila, _), (a, b) in zip(REPARTO, bloques):
        ref = f'I{fila}'
        ws[ref] = ArrayFormula(ref, f'=_xlfn.TEXTJOIN(" · ",TRUE,IF({h}$E${a}:$E${b}>0,'
                                    f'{h}$C${a}:$C${b}&" "&TEXT({h}$E${a}:$E${b},"0%"),""))')
        ws[ref].font = Font(name=F, size=9)
        ws[ref].alignment = Alignment(wrap_text=True, vertical='center')
        ws[ref].border = BOX
    ws.column_dimensions['I'].width = 44


def anadir(wb):
    bloques, _ = hoja_reparto(wb)
    enlazar_resumen(wb, bloques)


if __name__ == '__main__':
    libro = load_workbook(sys.argv[1])
    anadir(libro)
    libro.save(sys.argv[2])
    print(sys.argv[2])
