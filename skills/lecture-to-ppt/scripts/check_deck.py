"""Check traceability and drawing contracts, not scientific truth or visual meaning."""
import argparse
import collections
import hashlib
import json
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR
from build_deck import FONT, WIDTH, HEIGHT, SHAPE_PRESETS, load_plan, notes_for, outline_entries
from lxml import etree


def reference_style_matches(shape, preset):
    def signature(el):
        return (el.tag,tuple(sorted(el.attrib.items())),(el.text or '').strip(),tuple(signature(c) for c in el))
    actual=[signature(el) for el in shape._element.spPr if etree.QName(el).localname!='xfrm']
    expected=[signature(etree.fromstring(xml.encode('utf-8'))) for xml in SHAPE_PRESETS[preset]['properties_xml']]
    return actual==expected


def check_plan(plan, units, base):
    errors,warnings=[],[]
    def require(ok,msg):
        if not ok: errors.append(msg)
    require(plan.get('schema_version')==1,'Plan schema_version must be 1')
    require(plan.get('slide_language','en') in ('en','zh'),'slide_language must be en or zh')
    raw=json.loads((base/plan['source_units']).read_text(encoding='utf-8-sig'))
    canonical=raw['canonical_text']; covered=[0]*len(canonical)
    require(len(units)==len(raw['units']),'Duplicate source unit IDs')
    for u in raw['units']:
        a,b=u['start'],u['end']
        require(0<=a<b<=len(canonical) and canonical[a:b]==u['text'],f'Invalid source span: {u["id"]}')
        for k in range(max(0,a),min(b,len(canonical))): covered[k]+=1
    require(all(covered[k]==1 for k,c in enumerate(canonical) if not c.isspace()),'Source spans omit or overlap non-whitespace text')
    if raw.get('empty_origins'): warnings.append('Empty source blocks: '+', '.join(raw['empty_origins']))
    slides=plan['slides']; ids=[s['id'] for s in slides]
    require(len(ids)==len(set(ids)),'Duplicate slide IDs')
    require(bool(slides) and slides[0]['kind']=='cover','First slide must be cover')
    sections=[s['id'] for s in plan['sections']]
    require(len(sections)==len(set(sections)),'Duplicate section IDs')
    refs={r['id']:r for r in plan.get('references',[])}
    assets={a['id']:a for a in plan.get('assets',[])}
    require(len(refs)==len(plan.get('references',[])),'Duplicate reference IDs')
    require(len(assets)==len(plan.get('assets',[])),'Duplicate asset IDs')
    nums=[r['number'] for r in refs.values()]
    require(len(nums)==len(set(nums)),'Reference numbers must be globally unique')
    assignment=collections.Counter(); used_refs=set(); listed_refs=[]; outlines=[]
    for s in slides:
        sid=s['id']; kind=s['kind']
        require(bool(s.get('title','').strip()),f'{sid}: missing title')
        if kind not in ('cover','outline'):
            require(s.get('section') in sections,f'{sid}: unknown section')
        for uid in s.get('source_ids',[]):
            require(uid in units,f'{sid}: unknown source {uid}'); assignment[uid]+=1
        if kind not in ('cover','outline','references'):
            require(bool(s.get('source_ids')) or bool(s.get('supplement_reason')),f'{sid}: missing lecture source or supplement_reason')
        for rid in s.get('refs',[]):
            require(rid in refs,f'{sid}: unknown reference {rid}'); used_refs.add(rid)
        bullets=s.get('bullets',[])
        norm=[' '.join(b.casefold().split()) for b in bullets]
        require(len(norm)==len(set(norm)),f'{sid}: duplicate bullet')
        require(len(bullets)<=6,f'{sid}: more than six bullets; split the slide')
        if kind=='outline':
            selected=s.get('outline_sections',sections)
            require(1<=len(selected)<=5,f'{sid}: outline needs 1–5 sections')
            require(all(k in sections for k in selected),f'{sid}: invalid outline section')
            outlines.extend(selected)
        if kind=='table':
            require(1<=len(s['columns'])<=5 and 1<=len(s['rows'])<=6,f'{sid}: table too dense or empty')
            require(all(len(r)==len(s['columns']) for r in s['rows']),f'{sid}: ragged table')
            require(s.get('font_size',14)>=12,f'{sid}: table font below 12 pt')
            if 'column_widths' in s:
                require(len(s['column_widths'])==len(s['columns']) and abs(sum(s['column_widths'])-11.5)<.01,f'{sid}: invalid table widths')
        if kind=='cards':
            require(1<=len(s['cards'])<=4,f'{sid}: expected 1–4 cards')
            require(not(s.get('takeaway') and len(s['cards'])==4),f'{sid}: takeaway overlaps 2x2 cards; split page')
        if kind=='figure':
            require(s.get('asset_id') in assets,f'{sid}: missing asset')
            a=assets.get(s.get('asset_id'),{})
            require(a.get('ref_id') in s.get('refs',[]),f'{sid}: figure reference missing in page footer')
        if kind=='flow':
            require(all(n.get('style','card-dark' if n.get('emphasis') else 'card-light') in SHAPE_PRESETS for n in s['nodes']),f'{sid}: unknown reference shape preset')
            nodes={n['id']:n for n in s['nodes']}
            require(len(nodes)==len(s['nodes']),f'{sid}: duplicate node IDs')
            edge_ids=[e['id'] for e in s['edges']]
            require(len(edge_ids)==len(set(edge_ids)),f'{sid}: duplicate edge IDs')
            for e in s['edges']:
                require(e['from'] in nodes and e['to'] in nodes,f'{sid}: edge has unknown node')
                require(len(e['points'])>=2,f'{sid}: edge path missing')
                if e['from'] in nodes and e['to'] in nodes and len(e['points'])>=2:
                    for nid,pt in [(e['from'],e['points'][0]),(e['to'],e['points'][-1])]:
                        x,y,w,h=nodes[nid]['box']; px,py=pt
                        on_boundary=((abs(px-x)<.03 or abs(px-x-w)<.03) and y-.03<=py<=y+h+.03) or ((abs(py-y)<.03 or abs(py-y-h)<.03) and x-.03<=px<=x+w+.03)
                        require(on_boundary,f'{sid}: edge {e["id"]} endpoint misses node {nid}')
                    if e.get('label'): require('label_box' in e,f'{sid}: edge label lacks box')
        if kind=='references':
            require(1<=len(s['groups'])<=2,f'{sid}: references need 1–2 columns')
            require(s.get('font_size',12)>=10,f'{sid}: references font below 10 pt')
            for g in s['groups']:
                require(all(r in refs for r in g['ref_ids']),f'{sid}: unknown bibliography entry')
                listed_refs.extend(g['ref_ids'])
    require(collections.Counter(outlines)==collections.Counter(sections),'Outline must contain every section once')
    actual_order=list(dict.fromkeys(s.get('section') for s in slides if s['kind'] not in ('cover','outline')))
    require(actual_order==sections,'Section order differs from the outline')
    for sec in sections:
        pages=[i for i,s in enumerate(slides) if s.get('section')==sec and s['kind'] not in ('cover','outline')]
        require(bool(pages),f'Empty section: {sec}')
        require(not pages or pages==list(range(min(pages),max(pages)+1)),f'Noncontiguous section: {sec}')
    omitted={o['source_id']:o.get('reason','').strip() for o in plan.get('omitted',[])}
    require(len(omitted)==len(plan.get('omitted',[])),'Duplicate omission entries')
    for uid,reason in omitted.items():
        require(uid in units and bool(reason),f'Invalid omission: {uid}')
        require(assignment[uid]==0,f'Omitted unit also assigned: {uid}')
    shared=plan.get('shared_source_reasons',{})
    for uid in units:
        require(assignment[uid]>0 or uid in omitted,f'Unassigned lecture content: {uid}')
        require(assignment[uid]<=1 or bool(shared.get(uid)),f'Duplicate source assignment without reason: {uid}')
    require(len(listed_refs)==len(set(listed_refs)),'Duplicate bibliography entries')
    require(used_refs==set(listed_refs)==set(refs),'Citations, bibliography and reference registry must match')
    for rid,r in refs.items():
        require(all(r.get(k) for k in ('short','full','locator','status')),f'{rid}: incomplete reference metadata')
        require(r.get('status') in ('verified','provided_unverified','unresolved'),f'{rid}: invalid status')
        if r.get('status')!='verified': warnings.append(f'{rid}: {r.get("status")}')
        else: require(bool(r.get('verification_note')) and bool(r.get('checked_on')),f'{rid}: verified status lacks verification record')
    for aid,a in assets.items():
        path=base/a['file']
        require(path.is_file(),f'{aid}: missing image file')
        if path.is_file(): require(hashlib.sha256(path.read_bytes()).hexdigest()==a.get('sha256'),f'{aid}: image hash mismatch')
        require(a.get('ref_id') in refs,f'{aid}: invalid source reference')
        require(all(a.get(k) for k in ('panel','caption','origin','usage_basis','retrieved_on')),f'{aid}: incomplete image provenance')
    for claim in plan.get('claims',[]):
        require(claim.get('slide_id') in ids and claim.get('ref_id') in refs,f'Claim has unknown slide/reference: {claim.get("id")}')
        require(bool(claim.get('locator')) and bool(claim.get('support')),f'Claim lacks evidence location: {claim.get("id")}')
        if claim.get('status')!='verified': warnings.append(f'Claim {claim.get("id")}: {claim.get("status")}')
    return errors,warnings


def check_ppt(plan,units,path):
    errors=[]; prs=Presentation(path)
    def require(ok,msg):
        if not ok: errors.append(msg)
    require(len(prs.slides)==len(plan['slides']),'Slide count mismatch')
    require(abs(prs.slide_width/914400-WIDTH)<.01 and abs(prs.slide_height/914400-HEIGHT)<.01,'Wrong slide dimensions')
    ranges={s['id']:pages for s,pages in outline_entries(plan)}
    refs={r['id']:r for r in plan.get('references',[])}
    assets={a['id']:a for a in plan.get('assets',[])}
    for page,(s,sl) in enumerate(zip(plan['slides'],prs.slides),1):
        sid=s['id']; shapes={sh.name:sh for sh in sl.shapes}
        require(sl.name==sid,f'{sid}: slide order/name mismatch')
        require('title' in shapes and shapes['title'].text==s['title'],f'{sid}: title differs from plan')
        notes=sl.notes_slide.notes_text_frame.text if sl.has_notes_slide else ''
        require(notes==notes_for(s,units),f'{sid}: notes differ from assigned original lecture')
        if s['kind']=='cover':
            for name in ('cover-band','cover-corner-v','cover-corner-h','cover-accent','title','subtitle','presenter'):
                sh=shapes.get(name)
                require(sh is not None,f'{sid}: cover element missing: {name}')
                if sh is None: continue
                effects=sh._element.spPr.xpath('./a:effectLst')
                require(len(effects)==1 and len(effects[0])==0 and not sh._element.xpath('./p:style | .//a:outerShdw | .//a:innerShdw | .//a:prstShdw | .//a:effectDag | .//a:scene3d | .//a:sp3d'),f'{sid}: cover must be flat without shadow or theme effects: {name}')
        if s['kind']!='cover':
            title,bar=shapes.get('title'),shapes.get('title-bar')
            require(title is not None and bar is not None,f'{sid}: title/bar missing')
            if title is not None and bar is not None:
                require(abs((title.top+title.height/2)-(bar.top+bar.height/2))<9144 and title.text_frame.vertical_anchor==MSO_ANCHOR.MIDDLE,f'{sid}: title not centered with left bar')
            require('page-number' in shapes and shapes['page-number'].text==str(page),f'{sid}: stale page number')
            citation='; '.join(refs[k]['short'] for k in s.get('refs',[]))
            require('citation' in shapes and shapes['citation'].text==citation,f'{sid}: footer citation differs from plan')
        if s['kind']=='outline':
            for sec in s.get('outline_sections',ranges):
                sh=shapes.get('outline-pages:'+sec)
                require(sh is not None and sh.text==ranges.get(sec),f'{sid}: stale outline range {sec}')
        for sh in sl.shapes:
            require(sh.left>=-9144 and sh.top>=-9144 and sh.left+sh.width<=prs.slide_width+9144 and sh.top+sh.height<=prs.slide_height+9144,f'{sid}: shape outside canvas: {sh.name}')
            if s['kind']!='cover' and sh.name not in ('title','title-bar','citation','page-number','footer-rule'):
                require(sh.top+sh.height<=6.80*914400,f'{sid}: content intrudes into footer: {sh.name}')
            frames=[sh.text_frame] if sh.has_text_frame else []
            if sh.has_table: frames.extend(c.text_frame for row in sh.table.rows for c in row.cells)
            for tf in frames:
                for p in tf.paragraphs:
                    for r in p.runs:
                        if not r.text.strip(): continue
                        require(r.font.name==FONT,f'{sid}: unexpected font in {sh.name}')
                        ea=r._r.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}ea')
                        require(ea is not None and ea.get('typeface')==FONT,f'{sid}: missing East Asian font in {sh.name}')
        if s['kind']=='table':
            sh=shapes.get('comparison-table')
            require(sh is not None and sh.has_table,f'{sid}: editable table missing')
            if sh is not None and sh.has_table:
                actual=[[c.text for c in row.cells] for row in sh.table.rows]
                require(actual==[[str(x) for x in row] for row in [s['columns']]+s['rows']],f'{sid}: table values differ from plan')
        for j,b in enumerate(s.get('bullets',[])):
            sh=shapes.get(f'bullet:{j}')
            require(sh is not None and sh.text=='›  '+b,f'{sid}: bullet differs from plan')
        if s['kind']=='figure':
            a=assets[s['asset_id']]; sh=shapes.get('figure:'+a['id'])
            require(sh is not None and sh.shape_type==MSO_SHAPE_TYPE.PICTURE,f'{sid}: figure missing')
            if sh is not None and sh.shape_type==MSO_SHAPE_TYPE.PICTURE:
                require(hashlib.sha256(sh.image.blob).hexdigest()==a['sha256'],f'{sid}: embedded image differs from plan')
        if s['kind']=='references':
            for g in s['groups']:
                for rid in g['ref_ids']:
                    r=refs[rid]; sh=shapes.get('reference:'+rid)
                    require(sh is not None and sh.text==f'[{r["number"]}] '+r['full'],f'{sid}: bibliography differs from plan')
        if s['kind']=='cards':
            for j,c in enumerate(s['cards']):
                panel=shapes.get(f'card:{j}')
                require(panel is not None and reference_style_matches(panel,'card-light'),f'{sid}: card format differs from reference PPT')
                for field in ('title','body'):
                    sh=shapes.get(f'card-{field}:{j}')
                    require(sh is not None and sh.text==c[field],f'{sid}: card text differs from plan')
            if s.get('takeaway'):
                panel=shapes.get('takeaway-box')
                require(panel is not None and reference_style_matches(panel,'discussion'),f'{sid}: discussion block format differs from reference PPT')
                sh=shapes.get('takeaway')
                require(sh is not None and sh.text==s['takeaway'],f'{sid}: takeaway differs from plan')
        if s['kind']=='flow':
            for n in s['nodes']:
                sh=shapes.get('node:'+n['id'])
                require(sh is not None and sh.shape_type==MSO_SHAPE_TYPE.AUTO_SHAPE,f'{sid}: editable node missing')
                if sh is not None:
                    preset=n.get('style','card-dark' if n.get('emphasis') else 'card-light')
                    require(reference_style_matches(sh,preset),f'{sid}: flow frame format differs from reference PPT')
                    require(all(abs(v/914400-w)<.01 for v,w in zip((sh.left,sh.top,sh.width,sh.height),n['box'])),f'{sid}: node geometry differs from plan')
                for field,prefix in [('label','node-title:'),('detail','node-detail:')]:
                    if n.get(field):
                        tx=shapes.get(prefix+n['id'])
                        require(tx is not None and tx.text==n[field],f'{sid}: node text differs from plan')
            for e in s['edges']:
                for k,(a,b) in enumerate(zip(e['points'],e['points'][1:])):
                    sh=shapes.get(f'edge:{e["id"]}:{k}')
                    require(sh is not None and sh.shape_type==MSO_SHAPE_TYPE.LINE,f'{sid}: editable connector missing')
                    if sh is None: continue
                    actual=[sh.begin_x,sh.begin_y,sh.end_x,sh.end_y]
                    require(all(abs(v/914400-w)<.01 for v,w in zip(actual,a+b)),f'{sid}: wrong connector direction/geometry')
                    arrow=sh._element.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd')
                    require((arrow is not None and arrow.get('type')=='triangle')==(k==len(e['points'])-2),f'{sid}: wrong arrowhead')
    return errors


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('plan',type=Path); ap.add_argument('pptx',type=Path)
    ap.add_argument('--report',type=Path,required=True); ap.add_argument('--render-report',type=Path)
    args=ap.parse_args(); plan,units=load_plan(args.plan)
    errors,warnings=check_plan(plan,units,args.plan.parent)
    if not errors: errors.extend(check_ppt(plan,units,args.pptx))
    sha=hashlib.sha256(args.pptx.read_bytes()).hexdigest()
    render_status='not_checked'
    if args.render_report:
        rr=json.loads(args.render_report.read_text(encoding='utf-8-sig'))
        valid=rr.get('status')=='passed' and rr.get('pptx_sha256')==sha and rr.get('summary',{}).get('rendered_slides')==len(plan['slides'])
        render_status='passed' if valid else 'failed'
        if not valid: errors.append('Render report failed, stale or incomplete')
    result=dict(structure='passed' if not errors else 'failed',render=render_status,
                semantic_review='requires_agent_review',evidence_review='requires_agent_review',
                visual_review='requires_agent_review',pptx_sha256=sha,errors=errors,warnings=warnings)
    args.report.parent.mkdir(parents=True,exist_ok=True)
    args.report.write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(result,ensure_ascii=False))
    raise SystemExit(bool(errors))


if __name__=='__main__': main()
