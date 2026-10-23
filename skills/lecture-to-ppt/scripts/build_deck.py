"""Draw an agent-authored slide plan; does not summarize or verify research."""
import argparse
import json
from pathlib import Path
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement

FONT = 'Microsoft YaHei'
PURPLE, GOLD, INK, GRAY, PALE = '660874', 'A98452', '3D3D3D', '7F7F7F', 'F5F2F6'
WIDTH, HEIGHT = 13.333333, 7.5
SHAPE_PRESETS = json.loads((Path(__file__).resolve().parent.parent/'assets/reference-shapes.json').read_text(encoding='utf-8'))['presets']


def load_plan(path):
    plan = json.loads(path.read_text(encoding='utf-8-sig'))
    units = json.loads((path.parent / plan['source_units']).read_text(encoding='utf-8-sig'))
    return plan, {u['id']: u for u in units['units']}


def style_run(run, size, color, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._r.get_or_add_rPr()
    for tag in ('a:ea', 'a:cs'):
        el = rpr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}'+tag[2:])
        if el is None:
            el = OxmlElement(tag)
            rpr.append(el)
        el.set('typeface', FONT)


def text(slide, name, value, box, size=18, color=INK, bold=False, align=None):
    sh = slide.shapes.add_textbox(*(Inches(v) for v in box))
    sh.name = name
    tf = sh.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Inches(.03)
    tf.margin_right = Inches(.10)
    tf.margin_top = tf.margin_bottom = Inches(.02)
    for i, line in enumerate(value.split('\n')):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(0)
        p.space_after = Pt(4 if size >= 17 else 1)
        p.line_spacing = 1.12
        if align is not None:
            p.alignment = align
        style_run(p.add_run(), size, color, bold)
        p.runs[0].text = line
    return sh


def box(slide, name, coords, fill=PALE, rounded=True):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
                                *(Inches(v) for v in coords))
    sh.name = name
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(fill)
    sh.line.fill.background()
    sh._element.spPr.append(OxmlElement('a:effectLst'))
    if rounded:
        sh.adjustments[0] = .10
    return sh


def reference_box(slide, name, coords, preset):
    sh = box(slide, name, coords)
    for child in list(sh._element.spPr):
        if etree.QName(child).localname != 'xfrm':
            sh._element.spPr.remove(child)
    for xml in SHAPE_PRESETS[preset]['properties_xml']:
        sh._element.spPr.append(etree.fromstring(xml.encode('utf-8')))
    # Reference properties already explicitly define fill, line and an empty effect list.
    # Remove the default-theme style so it cannot add a shadow or bevel.
    style = sh._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}style')
    if style is not None:
        sh._element.remove(style)
    return sh


def line(slide, name, start, end, color='E5E5E5', arrow=False, weight=.6):
    sh = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                    *(Inches(v) for v in (*start, *end)))
    sh.name = name
    sh.line.color.rgb = RGBColor.from_string(color)
    sh.line.width = Pt(weight)
    sh._element.spPr.append(OxmlElement('a:effectLst'))
    if arrow:
        head = OxmlElement('a:tailEnd')
        head.set('type', 'triangle')
        sh.line._get_or_add_ln().append(head)
    return sh


def notes_for(s, units):
    notes = '\n\n'.join(units[k]['text'] for k in s.get('source_ids', []))
    if s.get('notes_extra'):
        notes += '\n\n[Editorial notes]\n' + s['notes_extra']
    return notes


def outline_entries(plan):
    entries = []
    for sec in plan['sections']:
        pages = [i for i,s in enumerate(plan['slides'],1) if s.get('section') == sec['id'] and s['kind'] not in ('cover','outline')]
        if pages:
            entries.append((sec, str(pages[0]) if len(pages)==1 else f'{pages[0]}–{pages[-1]}'))
    return entries


def put_image(slide, name, path, coords):
    x,y,w,h = coords
    with Image.open(path) as im:
        iw,ih = im.size
    scale = min(w/iw, h/ih)
    nw,nh = iw*scale,ih*scale
    sh = slide.shapes.add_picture(str(path), Inches(x+(w-nw)/2), Inches(y+(h-nh)/2),
                                  width=Inches(nw), height=Inches(nh))
    sh.name = name
    return sh


def build(plan, units, base, output):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(WIDTH), Inches(HEIGHT)
    prs.core_properties.title = plan['slides'][0]['title']
    prs.core_properties.author = plan.get('author', '')
    refs = {r['id']:r for r in plan.get('references',[])}
    assets = {a['id']:a for a in plan.get('assets',[])}
    for page,s in enumerate(plan['slides'],1):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        sl.name = s['id']
        kind = s['kind']
        if kind == 'cover':
            box(sl, 'cover-band', [.655,1.899,12.023,2.652], 'F2F2F2', False)
            box(sl, 'cover-corner-v', [.655,1.899,.20,1.10], PURPLE, False)
            box(sl, 'cover-corner-h', [.655,1.899,.90,.20], PURPLE, False)
            box(sl, 'cover-accent', [11.1,4.30,1.578,.25], PURPLE, False)
            text(sl,'title',s['title'],[1,2.25,11.2,1.35],38,PURPLE,True)
            text(sl,'subtitle',s.get('subtitle',''),[1,3.75,11,.65],20)
            text(sl,'presenter','\n'.join(x for x in (plan.get('author'),plan.get('date')) if x),[1,5.15,10,.9],16,GRAY)
            # Explicitly keep the cover flat, including its title text and accents.
            for sh in sl.shapes:
                for style in sh._element.xpath('./p:style'):
                    sh._element.remove(style)
                if not sh._element.spPr.xpath('./a:effectLst'):
                    sh._element.spPr.append(OxmlElement('a:effectLst'))
            if plan.get('logo'):
                put_image(sl,'logo',base/plan['logo'],[9.92,.44,2.76,1.08])
        else:
            box(sl,'title-bar',[.642,.634,.091,.652],PURPLE,False)
            title = text(sl,'title',s['title'],[.95,.335,11.8,1.25],29,PURPLE,True)
            title.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            title.text_frame.margin_top = title.text_frame.margin_bottom = 0
            for paragraph in title.text_frame.paragraphs:
                paragraph.space_after = Pt(0)
                paragraph.line_spacing = 1.0
            line(sl,'footer-rule',(.9,6.95),(12.4,6.95))
            short = '; '.join(refs[k]['short'] for k in s.get('refs',[]))
            text(sl,'citation',short,[.9,7.02,10.7,.32],10,GRAY)
            text(sl,'page-number',str(page),[11.9,7.02,.7,.32],10,GRAY,align=PP_ALIGN.RIGHT)
        if kind == 'outline':
            entries = outline_entries(plan)
            indices = s.get('outline_sections', [sec['id'] for sec,_ in entries])
            entries = [(sec,pages) for sec,pages in entries if sec['id'] in indices]
            for j,(sec,pages) in enumerate(entries):
                y = 1.82 + j*.96
                text(sl,f'outline-number:{sec["id"]}',f'{j+1:02}',[.9,y,.7,.4],20,GOLD)
                text(sl,f'outline-title:{sec["id"]}',sec['title'],[1.65,y,8.8,.42],19,PURPLE)
                text(sl,f'outline-desc:{sec["id"]}',sec.get('description',''),[1.65,y+.40,8.8,.34],12.5,GRAY)
                text(sl,f'outline-pages:{sec["id"]}',pages,[11.1,y,1.3,.4],12.5,GRAY,align=PP_ALIGN.RIGHT)
                if j<len(entries)-1: line(sl,f'outline-rule:{j}',(.9,y+.84),(12.4,y+.84))
        elif kind in ('bullets','figure'):
            y = 1.92
            if s.get('subtitle'):
                text(sl,'section-subtitle',s['subtitle'],[.95,1.42,11.5,.45],20,GOLD,True)
                y = 2.15
            width = 5.0 if kind == 'figure' else 11.3
            bullets = s.get('bullets',[])
            step = min(.95, (6.45-y)/max(1,len(bullets)))
            for j,b in enumerate(bullets):
                text(sl,f'bullet:{j}', '›  '+b,[.95,y+j*step,width,step-.06],18 if kind=='figure' else 20)
            if kind=='figure':
                a=assets[s['asset_id']]
                put_image(sl,'figure:'+a['id'],base/a['file'],[6.2,1.85,6.2,4.45])
                text(sl,'figure-caption',s.get('caption',a.get('caption','')),[6.2,6.35,6.2,.40],12,GRAY)
        elif kind == 'flow':
            for n in s['nodes']:
                x,y,w,h=n['box']
                preset = n.get('style','card-dark' if n.get('emphasis') else 'card-light')
                reference_box(sl,'node:'+n['id'],n['box'],preset)
                dark = SHAPE_PRESETS[preset]['fill'] == PURPLE
                text(sl,'node-title:'+n['id'],n['label'],[x+.10,y+.10,w-.20,.60],17,'FFFFFF' if dark else PURPLE,True,PP_ALIGN.CENTER)
                if n.get('detail'):
                    text(sl,'node-detail:'+n['id'],n['detail'],[x+.12,y+.77,w-.24,h-.86],13,'E8DDEB' if dark else GRAY,align=PP_ALIGN.CENTER)
            for e in s['edges']:
                for k,(a,b) in enumerate(zip(e['points'],e['points'][1:])):
                    line(sl,f'edge:{e["id"]}:{k}',a,b,GOLD,k==len(e['points'])-2,2.0)
                if e.get('label'):
                    text(sl,'edge-label:'+e['id'],e['label'],e['label_box'],12.5,GOLD)
        elif kind == 'table':
            headers,rows=s['columns'],s['rows']
            sh=sl.shapes.add_table(len(rows)+1,len(headers),Inches(.9),Inches(2.0),Inches(11.5),Inches(4.3))
            sh.name='comparison-table'
            table=sh.table
            widths=s.get('column_widths',[11.5/len(headers)]*len(headers))
            for c,w in zip(table.columns,widths): c.width=Inches(w)
            table.rows[0].height=Inches(.6)
            for row in list(table.rows)[1:]: row.height=Inches(3.7/len(rows))
            for ri,values in enumerate([headers]+rows):
                for ci,value in enumerate(values):
                    cell=table.cell(ri,ci)
                    cell.text=str(value)
                    cell.margin_left=cell.margin_right=Inches(.10)
                    cell.margin_top=cell.margin_bottom=Inches(.05)
                    cell.vertical_anchor=MSO_ANCHOR.MIDDLE
                    cell.fill.solid()
                    cell.fill.fore_color.rgb=RGBColor.from_string(PURPLE if ri==0 else PALE if ri%2==0 else 'FFFFFF')
                    for para in cell.text_frame.paragraphs:
                        para.space_after=Pt(0)
                        for run in para.runs: style_run(run,s.get('font_size',14),'FFFFFF' if ri==0 else PURPLE if ci==0 else INK,ri==0)
        elif kind == 'cards':
            cards=s['cards']; cols=2 if len(cards)==4 else len(cards)
            w=(11.65-.25*(cols-1))/cols
            for j,c in enumerate(cards):
                x=.9+(j%cols)*(w+.25); y=1.95+(j//cols)*2.22
                reference_box(sl,f'card:{j}',[x,y,w,2.0],'card-light')
                text(sl,f'card-title:{j}',c['title'],[x+.14,y+.13,w-.28,.56],14.5,PURPLE,True)
                text(sl,f'card-body:{j}',c['body'],[x+.14,y+.80,w-.28,1.04],17)
            if s.get('takeaway'):
                reference_box(sl,'takeaway-box',[.9,4.70,11.65,1.55],'discussion')
                text(sl,'takeaway',s['takeaway'],[1.1,4.90,11.25,1.15],18,'FFFFFF')
        elif kind == 'references':
            for j,g in enumerate(s['groups']):
                x=.9+j*5.85
                text(sl,f'ref-group:{j}',g['title'],[x,1.7,5.5,.45],18,PURPLE,True)
                y=2.25
                entries=g['ref_ids']; step=4.3/max(1,len(entries))
                for rid in entries:
                    r=refs[rid]
                    text(sl,'reference:'+rid,f'[{r["number"]}] '+r['full'],[x,y,5.45,step-.08],s.get('font_size',12))
                    y+=step
        elif kind != 'cover':
            raise ValueError('Unknown slide kind: '+kind)
        sl.notes_slide.notes_text_frame.text=notes_for(s,units)
    output.parent.mkdir(parents=True,exist_ok=True)
    prs.save(output)


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('plan',type=Path); ap.add_argument('output',type=Path)
    args=ap.parse_args()
    from check_deck import check_plan
    plan,units=load_plan(args.plan)
    errors,warnings=check_plan(plan,units,args.plan.parent)
    if errors: raise SystemExit('\n'.join(errors))
    build(plan,units,args.plan.parent,args.output)
    print(json.dumps({'output':str(args.output),'slides':len(plan['slides']),'warnings':warnings},ensure_ascii=False))


if __name__=='__main__': main()
