#!/usr/bin/env python3
"""Hoja «Mejora por palanca» del libro de coste de los KPIs de P2R de Ondupet.

Para cada palanca: su KPI, el dato actual, un % de mejora objetivo editable, el dato que quedaría y el ahorro estimado.

- El coste de un hallazgo es la distancia a la situación ideal. El % de mejora de la palanca es la parte de esa
  distancia que se cierra.
- Nuevo dato del KPI = actual − % × parte del KPI que es de la palanca × (actual − ideal).
- Ahorro = coste de los hallazgos de la palanca × %.
- La parte de cada KPI que es de cada palanca sale de la hoja «Reparto hallazgos» y de la tabla hallazgo → palanca.

Se usa desde generar_costes_kpis_ondupet.py o sobre un libro ya existente:
    python3 mejora_palancas_ondupet.py <libro.xlsx> <salida.xlsx>
Solo añade esta hoja; el resto del libro queda como está.
"""
import sys

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

from generar_costes_kpis_ondupet import EUR, F, GRIS, NAVY, PCT, cabecera, celda, criterio, subtitulo, titulo
from reparto_hallazgos_ondupet import HOJA as HOJA_REPARTO, REPARTO

HOJA = 'Mejora por palanca'
DS = "'Datos stock'!"

# KPI: (clave, nombre, unidad, dato actual, ideal, coste del KPI, KPI de Reparto, formato)
KPIS = [
    ('par', 'Paradas por falta de material', 'min de parada por t fabricada', '=ParadasHoras*60/TnFabricadas', 0,
     'ParadasCoste', 'Paradas por falta de material', '0.00'),
    ('cam', 'Cambios de formato', 'cambios por cada 100 t fabricadas', '=SUM(Cambios!$B$7:$B$9)/TnFabricadas*100',
     '=SUM(Cambios!$C$7:$C$9)/TnFabricadas*100', 'CambiosCoste', 'Cambios', '0.0'),
    ('sto', 'Días de stock de PT', 'días de cobertura',
     f'=SUMIF({DS}$F$5:$F$658,">0",{DS}$E$5:$E$658)/SUM({DS}$F$5:$F$658)',
     f'=(SUMIF({DS}$F$5:$F$658,">0",{DS}$E$5:$E$658)-SUMIF({DS}$F$5:$F$658,">0",{DS}$H$5:$H$658))'
     f'/SUM({DS}$F$5:$F$658)', 'StockCoste', 'Días de stock', '0.0'),
    ('ag0', 'Agotados por rotura de stock', '% de la venta (t)', '=Agot0T/Servicio!$B$10', 0, 'Agot0E',
     'Agotados · rotura de stock', '0.00%'),
    ('ag1', 'Agotados por falta de capacidad', '% de la venta (t)', '=Agot1T/Servicio!$B$10', 0, 'Agot1E',
     'Agotados · falta de capacidad', '0.00%'),
    ('ag2', 'Agotados por falta de materia prima', '% de la venta (t)', '=Agot2T/Servicio!$B$10', 0, 'Agot2E',
     'Agotados · falta de materia prima', '0.00%'),
    ('ag3', 'Agotados por fallo en la entrega', '% de la venta (t)', '=Agot3T/Servicio!$B$10', 0, 'Agot3E',
     'Agotados · fallo en la entrega', '0.00%'),
    ('ser', 'Servicio: kg a tiempo', '% de los kg expedidos', '=Servicio!$B$12', 1, 'ServCoste',
     'Servicio · venta futura perdida', '0.0%'),
]

# hallazgo → palanca (DICE, catálogo del 19/11); solo los que reciben coste de estos KPIs
HALLAZGO_PALANCA = [('HT-01', 'P2R-01'), ('HT-13', 'P2R-01'), ('HT-03', 'P2R-02'), ('HT-05', 'P2R-04'),
                    ('HT-06', 'P2R-05'), ('HT-08', 'P2R-06'), ('HT-09', 'P2R-06'), ('HT-11', 'P2R-08')]

# (palanca, nombre, hallazgos que cura en Ondupet, % de mejora objetivo, por qué, KPIs: el primero es el de la palanca)
PALANCAS = [
    ('P2R-01', 'Gestión de coberturas', 'HT-01 · HT-13', 0.30,
     'Cierre y consenso de la previsión, segmentación ABC y estrategia, y agente de desviaciones. El stock sin rotación '
     'tarda en liquidarse: el primer año se cierra solo una parte del hueco.', ['sto', 'ag0', 'ser']),
    ('P2R-02', 'Plan de capacidad', 'HT-03', 0.25,
     'La carga frente a la capacidad ayuda a decidir turnos y balanceo, pero el cuello (maquinistas por turno) no se '
     'resuelve solo con planificación.', ['ag1', 'par']),
    ('P2R-04', 'Promesa de fecha mediante CTP', 'HT-05', 0.50,
     'Con la fecha confirmada con temporales y capacidad libre se deja de prometer lo que no se puede cumplir.', ['ser']),
    ('P2R-05', 'Análisis de las excepciones', 'HT-06 · HT-15', 0.50,
     'El agente de faltas y la sincronización de la bobina atacan la causa principal: en la mayoría de las esperas la '
     'extrusora estaba disponible.', ['par', 'ag2']),
    ('P2R-06', 'Programación estable y optimizada', 'HT-08 · HT-09 · HT-12', 0.30,
     'El optimizador de secuencia y las reglas de urgencias quitan cambios, pero el ideal «mínimo mensual» no se alcanza '
     'entero porque choca con el stock.', ['cam', 'par', 'ser']),
    ('P2R-08', 'Control del servicio', 'HT-11 · HT-14', 0.40,
     'El informe de pedidos en riesgo y el aviso anticipado recuperan parte de los atrasos antes de que lleguen.',
     ['ser', 'ag3']),
]


def bloques_reparto():
    """Filas de cada KPI en la hoja de reparto (empieza en la fila 7, en el orden de REPARTO)."""
    r, out = 7, {}
    for kpi, _, _, filas in REPARTO:
        out[kpi] = (r, r + len(filas) - 1)
        r += len(filas)
    return out


def hoja_mejora(wb):
    if HOJA in wb.sheetnames:
        del wb[HOJA]
    pos = wb.sheetnames.index(HOJA_REPARTO) + 1 if HOJA_REPARTO in wb.sheetnames else 1
    ws = wb.create_sheet(HOJA, pos)
    titulo(ws, 'Mejora objetivo y ahorro por palanca · Ondupet',
           'Cambia el % de mejora de cada palanca (celda amarilla): se recalculan el nuevo dato de sus KPIs y el ahorro.')
    criterio(ws, 3, 12,
             'Cómo se calcula: el coste de cada hallazgo es la distancia a la situación ideal, y el % de mejora objetivo es '
             'la parte de esa distancia que cierra la palanca.\n'
             '• Ahorro = coste de los hallazgos de la palanca × % de mejora.\n'
             '• Nuevo dato = actual − % de mejora × parte del KPI que es de la palanca × (actual − ideal). La parte sale de '
             'la hoja Reparto hallazgos: una palanca solo mueve su parte del KPI.\n'
             '• Los % de partida son una propuesta. El coste del servicio va por bandas, así que su ahorro es aproximado.',
             50)
    rep = bloques_reparto()
    nk = len(KPIS)
    filas_pal = sum(len(p[5]) for p in PALANCAS)

    # posiciones: tabla de palancas, luego KPIs y luego hallazgo → palanca
    p0 = 7
    p_tot = p0 + filas_pal
    k_sub = p_tot + 3
    k0 = k_sub + 2
    k_tot = k0 + nk
    m_sub = k_tot + 3
    m0 = m_sub + 2
    m1 = m0 + len(HALLAZGO_PALANCA) - 1
    fila_kpi = {k[0]: k0 + i for i, k in enumerate(KPIS)}

    # ---- tabla de palancas
    subtitulo(ws, 5, 'Palancas: KPI, mejora objetivo y ahorro')
    cabecera(ws, 6, 1, ['Palanca', 'Hallazgos que cura', 'KPI', 'Unidad', 'Dato actual', 'Ideal', '% de mejora objetivo',
                        'Parte del KPI que es de la palanca', 'Nuevo dato', 'Coste de sus hallazgos (€/año)',
                        'Ahorro estimado (€/año)', 'Ahorro de la palanca (€/año)', 'Por qué este %'],
             [30, 15, 30, 22, 11, 10, 11, 12, 11, 15, 14, 15, 60])
    ws.row_dimensions[6].height = 42
    r = p0
    for pal, nombre, halls, pct, porque, kpis in PALANCAS:
        a, b = r, r + len(kpis) - 1
        for k, clave in enumerate(kpis):
            fila = a + k
            kr = fila_kpi[clave]
            kpi = next(x for x in KPIS if x[0] == clave)
            ra, rb = rep[kpi[6]]
            fmt = kpi[7]
            celda(ws, fila, 1, f'{pal} · {nombre}' if k == 0 else None, bold=True, wrap=True)
            celda(ws, fila, 2, halls if k == 0 else None, wrap=True, centro=True)
            celda(ws, fila, 3, f'=A{kr}', bold=k == 0, wrap=True)
            celda(ws, fila, 4, f'=B{kr}', wrap=True)
            celda(ws, fila, 5, f'=C{kr}', fmt, centro=True)
            celda(ws, fila, 6, f'=D{kr}', fmt, centro=True)
            if k == 0:
                celda(ws, fila, 7, pct, PCT, centro=True, entrada=True)
            else:
                celda(ws, fila, 7, f'=G{a}', PCT, centro=True, color=GRIS)
            coste = (f"SUMPRODUCT('{HOJA_REPARTO}'!$F${ra}:$F${rb}*"
                     f"COUNTIFS($A${m0}:$A${m1},'{HOJA_REPARTO}'!$C${ra}:$C${rb},$B${m0}:$B${m1},\"{pal}\"))")
            celda(ws, fila, 10, f'={coste}', EUR)
            celda(ws, fila, 8, f'=IFERROR(J{fila}/G{kr},0)', PCT, centro=True)
            celda(ws, fila, 9, f'=E{fila}-G{fila}*H{fila}*(E{fila}-F{fila})', fmt, centro=True, bold=True)
            celda(ws, fila, 11, f'=J{fila}*G{fila}', EUR)
            celda(ws, fila, 12, f'=SUM(K{a}:K{b})' if k == 0 else None, EUR, bold=True, centro=True)
            celda(ws, fila, 13, porque if k == 0 else None, wrap=True)
            ws.row_dimensions[fila].height = 30
        if b > a:
            for col in (1, 2, 12, 13):
                ws.merge_cells(start_row=a, start_column=col, end_row=b, end_column=col)
        for col in (1, 2, 12, 13):
            ws.cell(a, col).alignment = Alignment(wrap_text=True, vertical='center',
                                                  horizontal='center' if col in (2, 12) else None)
        r = b + 1
    celda(ws, p_tot, 1, 'Total palancas', bold=True)
    celda(ws, p_tot, 10, f'=SUM(J{p0}:J{p_tot - 1})', EUR, bold=True)
    celda(ws, p_tot, 11, f'=SUM(K{p0}:K{p_tot - 1})', EUR, bold=True)
    celda(ws, p_tot, 12, f'=SUM(L{p0}:L{p_tot - 1})', EUR, bold=True)
    celda(ws, p_tot, 13, f'=IFERROR("Ahorro del "&TEXT(L{p_tot}/Resumen!$G$13,"0%")&" del coste total de los KPIs ("'
                         f'&TEXT(Resumen!$G$13,"#,##0")&" €)","")', bold=True)
    c = ws.cell(p_tot + 1, 1, '• Lo que la hoja Reparto hallazgos manda a «Fuera de P2R» no lo cura ninguna palanca: ese KPI '
                              'no llega al ideal aunque la mejora sea del 100 %.')
    c.font = Font(name=F, size=9, italic=True, color=GRIS)

    # ---- KPIs con todas las palancas
    subtitulo(ws, k_sub, 'Cómo quedan los KPIs con todas las palancas')
    cabecera(ws, k_sub + 1, 1, ['KPI', 'Unidad', 'Dato actual', 'Ideal', 'Nuevo dato', 'Hueco que se cierra',
                                'Coste actual (€/año)', 'Ahorro (€/año)', 'Coste que queda (€/año)'])
    ws.row_dimensions[k_sub + 1].height = 30
    rng = lambda col: f'${col}${p0}:${col}${p_tot - 1}'
    for i, (clave, nombre, unidad, actual, ideal, coste, _, fmt) in enumerate(KPIS):
        fila = k0 + i
        celda(ws, fila, 1, nombre, bold=True, wrap=True)
        celda(ws, fila, 2, unidad, wrap=True)
        celda(ws, fila, 3, actual, fmt, centro=True)
        celda(ws, fila, 4, ideal, fmt, centro=True)
        celda(ws, fila, 6, f'=SUMPRODUCT(({rng("C")}=A{fila})*{rng("G")}*{rng("H")})', PCT, centro=True)
        celda(ws, fila, 5, f'=C{fila}-F{fila}*(C{fila}-D{fila})', fmt, centro=True, bold=True)
        celda(ws, fila, 7, f'={coste}', EUR)
        celda(ws, fila, 8, f'=SUMIF({rng("C")},A{fila},{rng("K")})', EUR)
        celda(ws, fila, 9, f'=G{fila}-H{fila}', EUR)
        ws.row_dimensions[fila].height = 26
    celda(ws, k_tot, 1, 'Total', bold=True)
    for col in 'GHI':
        celda(ws, k_tot, ' ABCDEFGHI'.index(col), f'=SUM({col}{k0}:{col}{k_tot - 1})', EUR, bold=True)
    c = ws.cell(k_tot + 1, 1, '• Días de stock de PT = stock medio ÷ consumo diario, de las fotos de stock desde el '
                              '26/03/2026, sin el stock que no tiene consumo calculado ni las bobinas sin peso. Ideal = '
                              'los mismos días sin el exceso sobre la cobertura objetivo.')
    c.font = Font(name=F, size=9, italic=True, color=GRIS)

    # ---- hallazgo → palanca
    subtitulo(ws, m_sub, 'De qué palanca cuelga cada hallazgo (DICE)')
    cabecera(ws, m_sub + 1, 1, ['Hallazgo', 'Palanca'])
    for i, (h, p) in enumerate(HALLAZGO_PALANCA):
        celda(ws, m0 + i, 1, h, centro=True, bold=True)
        celda(ws, m0 + i, 2, p, centro=True)
    c = ws.cell(m1 + 1, 1, '• HT-12, HT-14 y HT-15 son de esfuerzo: no reciben coste de estos KPIs.')
    c.font = Font(name=F, size=9, italic=True, color=GRIS)
    ws.freeze_panes = 'C7'
    ws.sheet_view.zoomScale = 90
    return ws


if __name__ == '__main__':
    libro = load_workbook(sys.argv[1])
    hoja_mejora(libro)
    libro.save(sys.argv[2])
    print(sys.argv[2])
