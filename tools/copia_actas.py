#!/usr/bin/env python3
"""Arma la copia en Excel de Actas Italia (para tener sin internet).
Uso: python3 copia_actas.py <resultado_supabase.json|data.json> <salida.xlsx>
La entrada es el JSON {actas, apec, cpec} que devuelve la consulta de la tarea semanal
(sirve tanto el JSON crudo como el texto que devuelve execute_sql)."""
import json, re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def leer(path):
    t = open(path, encoding='utf-8').read()
    try:
        j = json.loads(t)
        if isinstance(j, dict) and 'result' in j:
            t = j['result']
        elif isinstance(j, dict) and 'actas' in j:
            return j
    except Exception:
        pass
    m = re.search(r'\[\s*\{\s*"data"\s*:\s*(\{.*\})\s*\}\s*\]', t, re.S)
    if not m:
        raise SystemExit('No encontré el JSON de datos')
    return json.loads(m.group(1))

def fecha(d):
    if not d: return ''
    d = str(d)[:10]
    if re.match(r'\d{4}-\d{2}-\d{2}', d):
        y, mo, dd = d.split('-'); return f'{dd}/{mo}/{y}'
    return d

ETAPA = {'pedida': 'Pedida', 'reclamada': 'Reclamada', 'entregada': 'Entregada', 'negativa': 'Negativa'}
thin = Side(style='thin', color='ECE4D6')

def hoja(wb, nombre, cols, filas, color):
    ws = wb.create_sheet(nombre)
    for i, (t, k, w) in enumerate(cols, 1):
        c = ws.cell(row=1, column=i, value=t)
        c.fill = PatternFill('solid', fgColor=color)
        c.font = Font(bold=True, color='FFFFFF', name='Calibri', size=11)
        c.alignment = Alignment(vertical='center', wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 22
    for r, f in enumerate(filas, 2):
        for i, (t, k, w) in enumerate(cols, 1):
            v = f.get(k, '')
            if isinstance(v, list): v = ', '.join(map(str, v))
            c = ws.cell(row=r, column=i, value=v if v is not None else '')
            c.font = Font(name='Calibri', size=10, color='3B4457')
            c.alignment = Alignment(vertical='top', wrap_text=True)
            c.border = Border(bottom=thin)
            if r % 2 == 0: c.fill = PatternFill('solid', fgColor='FDF8EF')
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    return ws

def main(inp, out):
    d = leer(inp)
    apec = {a['acta_id']: a for a in (d.get('apec') or [])}
    base = [('ID','id',7),('Cargada','fecha',11),('Acta de','avo',30),('Tipo','tipo',13),('Comuna','comuna',24),('Provincia','provincia',14),
            ('Padres','padres',26),('Cliente','cliente',22),('Parentesco','parentesco',12),('Pedida por','pedida_by',12),('Etapa','etapa',11),
            ('Novedad','novedad',40),('Notas','notas',40)]
    extra = [('Estado PEC','pec_estado',13),('Qué hacer (PEC)','pec_nota',50),('Último envío','pec_env',12),('Última respuesta','pec_resp',13)]
    proc, fin = [], []
    for a in d.get('actas') or []:
        f = dict(a); f['fecha'] = fecha(a.get('fecha')); f['etapa'] = ETAPA.get(a.get('etapa'), a.get('etapa') or '')
        p = apec.get(a['id'])
        f['pec_estado'] = p['estado'] if p else ''; f['pec_nota'] = (p.get('nota') or '') if p else ''
        f['pec_env'] = fecha(p.get('ult_env')) if p else ''; f['pec_resp'] = fecha(p.get('ult_resp')) if p else ''
        (proc if a.get('estado') == 'proceso' else fin).append(f)
    wb = Workbook(); wb.remove(wb.active)
    hoja(wb, 'En proceso', base + extra, proc, '16213A')
    hoja(wb, 'Finalizados', base, fin, '6B7385')
    cc = [('Comuna','comuna',24),('Sigla','sigla',7),('Región','region',14),('PEC','emails',34),('Semáforo','semaforo',10),('Pide busta','pide_busta',11),
          ('Costo','costo',18),('Requisitos','requisitos',30),('Demora (días)','demora_dias',11),('Pedidos','n_pedidos',9),('Respuestas','n_respuestas',10),
          ('Último pedido','ultimo_pedido',12),('Última respuesta','ultima_respuesta',13),('Qué hacer','que_hacer',40),('Historia','resumen',60)]
    cp = []
    for c in d.get('cpec') or []:
        c = dict(c); c['ultimo_pedido'] = fecha(c.get('ultimo_pedido')); c['ultima_respuesta'] = fecha(c.get('ultima_respuesta')); cp.append(c)
    hoja(wb, 'Comunas PEC', cc, cp, '0A8F4A')
    wb.save(out)
    print(f'OK: {len(proc)} en proceso, {len(fin)} finalizadas, {len(cp)} comunas -> {out}')

if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
