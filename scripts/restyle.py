import re, sys, os
BASE = os.path.expanduser('~/mnt/mi-webpart/src/webparts')
FILES = ['areas/AreasWebPart.ts','documentos/DocumentosWebPart.ts','aplicaciones/AplicacionesWebPart.ts',
         'soporteTI/SoporteTIWebPart.ts','directorioCompleto/DirectorioCompletoWebPart.ts','directorio/DirectorioWebPart.ts',
         'noticias/NoticiasWebPart.ts','noticiaDetalle/NoticiaDetalleWebPart.ts','avisosUrgentes/AvisosUrgentesWebPart.ts',
         'mapaGlobal/MapaGlobalWebPart.ts','heroInicio/HeroInicioWebPart.ts']
SKIP = ['ico','chip','-ext','-dep ','.apps-n','app-logo','dir-av','-foto','imagen','-copiar','-q-cat','sti-dato','av-punto','mg-dot','scrollbar','av-flecha','-persona-foto','area-icono','-badge','-plus','-pasos']
INPUT = ['buscar','input','-depto','select']
BTN = ['.sti-btn','.docs-btn','.dir-mas','.noticias-mas','.hero-mensaje-boton']
FONT_OLD = "font-family: 'Arimo', Arial, sans-serif"
FONT_NEW = "font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif"
changes = {}
for rel in FILES:
    p = os.path.join(BASE, rel)
    if not os.path.exists(p):
        print('NO EXISTE', rel); continue
    s = open(p, encoding='utf-8').read()
    o = s
    s = s.replace(FONT_OLD, FONT_NEW)
    out = []
    for line in s.split('\n'):
        l = line
        if 'border-radius' in l and '<' not in l[:6]:
            m = re.search(r'border-radius:\s*(\d+)px(\s+\d+px\s+0\s+0)?', l)
            if m:
                n = int(m.group(1))
                if any(b in l for b in BTN) and n in (4, 6, 8):
                    l = re.sub(r'border-radius:\s*\d+px', 'border-radius: 50px', l, count=1)
                elif any(k in l for k in INPUT) and n in (6, 8, 10):
                    l = re.sub(r'border-radius:\s*\d+px', 'border-radius: 14px', l, count=1)
                elif not any(k in l for k in SKIP) and n in (6, 8, 10, 12, 14):
                    if m.group(2):  # 6px 6px 0 0
                        l = re.sub(r'border-radius:\s*\d+px\s+\d+px\s+0\s+0', 'border-radius: 20px 20px 0 0', l, count=1)
                    else:
                        l = re.sub(r'border-radius:\s*\d+px', 'border-radius: 20px', l, count=1)
        l = l.replace('border: 1px solid #e5e5e5', 'border: 1px solid transparent')
        l = l.replace('border-left: 4px solid #D70D17; border-radius', 'border-radius')
        # titulos de seccion
        if re.search(r'\bh2 \{', l) and 'border-left: 4px solid #D70D17' in l:
            l = l.replace(' padding-left: 12px;', '').replace(' border-left: 4px solid #D70D17;', '')
            l = l.replace('font-size: 28px;', 'font-size: 40px; font-weight: 700; letter-spacing: -.01em;').replace('color: #282323;', 'color: #313131;')
        elif re.search(r'(noticias-header|mg-header|av-header) h2 \{', l):
            l = l.replace('font-size: 24px;', 'font-size: 34px; font-weight: 700; letter-spacing: -.01em;').replace('color: #282323;', 'color: #313131;')
        elif re.search(r'\bh2 \{ font-size: 23px; \}', l):
            l = l.replace('font-size: 23px;', 'font-size: 30px;')
        l = l.replace('-header h2 { font-size: 20px; }', '-header h2 { font-size: 26px; }')
        l = re.sub(r'(-intro \{ margin: 8px 0 0; font-size: )15px;', r'\g<1>18px;', l)
        out.append(l)
    s = '\n'.join(out)
    if rel.startswith('directorio/'):
        s = s.replace('.directorio-titulo { font-size: 20px; font-weight: 700; color: #282323; margin: 0 0 14px; }', '.directorio-titulo { font-size: 34px; font-weight: 700; letter-spacing: -.01em; color: #313131; margin: 0 0 14px; }')
    if rel.startswith('heroInicio/'):
        s = s.replace('display: flex; flex-wrap: wrap; gap: 0;', 'display: flex; flex-wrap: wrap; gap: 16px;')
        s = s.replace('border-radius: 20px; overflow: hidden;\n          box-shadow: 0 2px 10px rgba(0,0,0,0.08);', '')
        s = re.sub(r'(\.hero-mensaje \{\n\s+flex: 1 1 260px;)', r'\1 border-radius: 20px;', s)
        s = re.sub(r'(\.hero-video \{\n\s+flex: 2 1 420px;)', r'\1 border-radius: 20px; overflow: hidden;', s)
        s = re.sub(r'(\.hero-noticias \{\n\s+flex: 1 1 260px;)', r'\1 border-radius: 20px;', s)
        s = s.replace('.hero-mensaje-texto { font-size: 20px;', '.hero-mensaje-texto { font-size: 24px;')
        s = s.replace('padding: 10px 22px; font-size: 14px; font-weight: 600;', 'padding: 12px 30px; font-size: 16px; font-weight: 500;')
        s = s.replace('.hero-wrapper { border-radius: 0; }', '.hero-wrapper { gap: 12px; }')
    if s != o:
        open(p, 'w', encoding='utf-8').write(s)
        changes[rel] = sum(1 for a, b in zip(o.split('\n'), s.split('\n')) if a != b)
print(changes)
