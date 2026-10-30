"""LSA screening: concentrations are always in M; source workbooks are never modified."""
import copy, io, math, re, sys, zipfile, json, os, tempfile
from pathlib import Path
from collections import defaultdict
import openpyxl
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Font, Alignment


def load(path):
    # Some LSA exports have a 7-digit ARGB. Left-pad alpha, preserving RGB.
    buf = io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(buf, 'w') as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == 'xl/styles.xml':
                data = re.sub(rb'rgb="([0-9a-fA-F]{1,7})"', lambda m: b'rgb="'+m[1].zfill(8)+b'"', data)
            dst.writestr(item, data)
    buf.seek(0)
    return openpyxl.load_workbook(buf)


def num(v):
    try:
        x = float(v)
        return x if math.isfinite(x) else None
    except (TypeError, ValueError):
        return None


def key(row):
    # Bay + position + ligand prevents mixing duplicate ligand names on different spots.
    return tuple(str(row[i].value or '').strip() for i in (1, 2, 3))


def read(path):
    w = load(path)
    for name in ('Kinetic Snapshot','Kinetic Tables','Report Point Analyte','Report Point Immobilization'):
        if name not in w: raise ValueError(f'{Path(path).name}: 缺少工作表 {name}')
    s = w['Kinetic Snapshot']; a = w['Report Point Analyte']
    if s['M1'].value != 'KD (M)' or a['G3'].value != 'Conc' or a['I3'].value != 'RU':
        raise ValueError(f'{Path(path).name}: 表头不符合提供的 LSA 模板')
    points = defaultdict(list)
    for row in a.iter_rows(min_row=4):
        if row[3].value: points[key(row)].append(row)
    fits = {}
    for row in s.iter_rows(min_row=2):
        if not row[3].value: continue
        k = key(row)
        if k in fits: raise ValueError(f'{path}: 重复分子/位置 {k}')
        rs = points.get(k, [])
        cs = [num(r[6].value) for r in rs]
        if not rs or any(c is None or c <= 0 for c in cs):
            raise ValueError(f'{path}: {k} 缺少有效浓度')
        cmax = max(cs)
        responses = [num(r[8].value) for r,c in zip(rs,cs) if math.isclose(c,cmax,rel_tol=1e-9)]
        # Multiple injections at maximum concentration must all meet the threshold.
        response = min(responses) if responses and all(v is not None for v in responses) else None
        kd, rmax, sd = (num(row[i].value) for i in (12,14,16))
        reasons = []
        if response is None or response < 10: reasons.append('最高浓度 Response<10 或缺失')
        if kd is None or kd <= 0 or cmax < 10*kd: reasons.append('最高浓度<10×KD 或 KD无效')
        if rmax is None or rmax <= 0 or sd is None or sd < 0 or sd >= .1*rmax: reasons.append('Res sd≥10%×Rmax 或参数无效')
        fits[k] = dict(row=row[0].row, cmax=cmax, response=response,kd=kd,rmax=rmax,sd=sd,reasons=reasons)
    return dict(path=Path(path),w=w,fits=fits,points=points)


def copyrow(src, sr, dst, dr):
    for row in src.iter_rows(min_row=sr,max_row=sr):
        for c in row:
            d = dst.cell(dr,c.column,c.value)
            if c.has_style:
                for attr in ('font','fill','border','alignment','protection'): setattr(d,attr,copy.copy(getattr(c,attr)))
            if c.number_format: d.number_format=c.number_format
            if c.hyperlink: d._hyperlink=copy.copy(c.hyperlink)
            if c.comment: d.comment=copy.copy(c.comment)
    dst.row_dimensions[dr].height=src.row_dimensions[sr].height


def add_image(src, row, dst, newrow):
    found=[im for im in src._images if hasattr(im.anchor,'_from') and im.anchor._from.row==row-1 and im.anchor._from.col==17]
    if len(found)!=1: raise ValueError(f'{src.title} 第{row}行曲线数量异常: {len(found)}')
    im=found[0]; img=Image(io.BytesIO(im._data()))
    # Fixed cell 560×180px with padding; aspect ratio preserved.
    scale=min(544/img.width,164/img.height)
    width,height=img.width*scale,img.height*scale
    img.anchor=OneCellAnchor(_from=AnchorMarker(col=17,row=newrow-1,colOff=int((560-width)/2*9525),rowOff=int((180-height)/2*9525)),ext=XDRPositiveSize2D(int(width*9525),int(height*9525)))
    dst.add_image(img);dst.row_dimensions[newrow].height=135


def process(paths, output):
    paths=[Path(p).resolve() for p in paths];output=Path(output).resolve()
    if len(paths)!=3 or len(set(paths))!=3: raise ValueError('请选择三份不同的报告')
    if output in paths: raise ValueError('输出不能覆盖输入报告')
    reports=[read(p) for p in paths]
    allkeys=list(dict.fromkeys(k for r in reports for k in r['fits']))
    chosen={}; audit=[]; nonbinding=set()
    for k in allkeys:
        candidates=[(r,r['fits'][k]) for r in reports if k in r['fits']]
        valid=[(r,f) for r,f in candidates if not f['reasons']]
        # Low signal is a reportable outcome, not a valid kinetic-fit selection.
        all_low = all(f['response'] is not None and f['response'] < 10 for r,f in candidates)
        if all_low:
            high = [(r,f) for r,f in candidates if math.isclose(f['cmax'], 1e-6, rel_tol=1e-9)]
            if len(high) != 1:
                raise ValueError(f'{k}: 无结合结果需有且仅有一份最高浓度1000nM报告')
            chosen[k] = high[0]
            nonbinding.add(k)
        if valid:
            cmin=min(f['cmax'] for r,f in valid)
            best=[(r,f) for r,f in valid if math.isclose(f['cmax'],cmin,rel_tol=1e-9)]
            if len(best)>1: raise ValueError(f'{k}: 多份合格报告最高浓度相同，无法唯一选择')
            chosen[k]=best[0]
        for r,f in candidates:
            selected=k in chosen and chosen[k][0] is r
            status = ('保留（无结合）' if k in nonbinding else '入选') if selected else '淘汰'
            reason = '；'.join(f['reasons']) if f['reasons'] else ('' if selected else '已有更低浓度合格报告')
            if selected and k in nonbinding:
                reason = '无结合：按1000nM报告保留原数据和曲线；原拟合参数不视为合格拟合。' + reason
            audit.append([*k,r['path'].name,f['cmax'],f['response'],f['kd'],f['rmax'],f['sd'],status,reason])
    out=openpyxl.Workbook();out.remove(out.active)
    headers={'Kinetic Snapshot':1,'Kinetic Tables':5,'Report Point Analyte':3,'Report Point Immobilization':3}
    for name,h in headers.items():
        dst=out.create_sheet(name);src=reports[0]['w'][name]
        for col,dim in src.column_dimensions.items(): dst.column_dimensions[col]=copy.copy(dim)
        for rr in range(1,h+1): copyrow(src,rr,dst,rr)
        for merged in src.merged_cells.ranges:
            if merged.max_row<=h: dst.merge_cells(str(merged))
        dst.freeze_panes=f'A{h+1}'
        if name=='Kinetic Snapshot':
            dst.column_dimensions['R'].width=(560-5)/7
            dst.cell(1,19,'结论'); dst.cell(1,20,'来源报告')
            dst.column_dimensions['S'].width=22; dst.column_dimensions['T'].width=30
        if name=='Kinetic Tables':
            dst.cell(h,14,'结论'); dst.cell(h,15,'来源报告')
            dst.column_dimensions['N'].width=22; dst.column_dimensions['O'].width=30
        dr=h+1
        for k,(r,f) in chosen.items():
            src=r['w'][name]
            if name=='Kinetic Snapshot': rows=[f['row']]
            elif name=='Report Point Analyte': rows=[row[0].row for row in r['points'][k]]
            elif name=='Kinetic Tables':
                rows=[row[0].row for row in src.iter_rows(min_row=6) if str(row[1].value)==str(r['w']['Kinetic Snapshot'].cell(f['row'],1).value) and str(row[2].value)==k[2]]
            else: rows=[row[0].row for row in src.iter_rows(min_row=4) if str(row[0].value)==str(r['w']['Kinetic Snapshot'].cell(f['row'],1).value) and str(row[1].value)==k[2]]
            if not rows: raise ValueError(f'{r["path"].name}: {name} 缺少 {k} 的对应数据')
            for rr in rows:
                copyrow(src,rr,dst,dr)
                if name=='Kinetic Snapshot':
                    add_image(src,rr,dst,dr)
                    dst.cell(dr,19,'无结合' if k in nonbinding else '拟合合格')
                    dst.cell(dr,20,r['path'].name)
                if name=='Kinetic Tables':
                    dst.cell(dr,14,'无结合' if k in nonbinding else '拟合合格')
                    dst.cell(dr,15,r['path'].name)
                dr+=1
    # The original Kinetic Array is a whole-run overview image and cannot represent a mixed-source selection.
    s=out.create_sheet('Kinetic Array',1);s['A1']='混合报告不沿用原始整板总览；各分子拟合曲线见 Kinetic Snapshot。'
    s=out.create_sheet('筛选明细');s.append(['Bay','Position','Ligand Name','来源报告','最高浓度(M)','Response(RU)','KD(M)','Rmax','Res sd','结果','原因'])
    for row in audit:s.append(row)
    s.freeze_panes='A2';s.auto_filter.ref=s.dimensions
    for c in s[1]:c.font=Font(bold=True)
    for col in ('C','D','K'):s.column_dimensions[col].width=55
    for col in ('E','F','G','H','I'):s.column_dimensions[col].width=20
    s=out.create_sheet('结果汇总')
    s.append(['Bay','Position','Ligand Name','结论','来源报告','最高浓度(M)','Response(RU)','KD(M)','Rmax','Res sd','备注'])
    for k,(r,f) in chosen.items():
        s.append([*k,'无结合' if k in nonbinding else '拟合合格',r['path'].name,f['cmax'],f['response'],f['kd'],f['rmax'],f['sd'], '按1000nM原结果汇报，不视为合格拟合' if k in nonbinding else ''])
    s.freeze_panes='A2'; s.auto_filter.ref=s.dimensions
    for col in ('C','E','K'): s.column_dimensions[col].width=55
    for col in ('D','F','G','H','I','J'): s.column_dimensions[col].width=20
    s=out.create_sheet('规则说明')
    for text in ['最高浓度从 Report Point Analyte G列读取，单位 M，不使用文件名。','按 Bay + Position + Ligand Name 匹配。','结合候选要求最高浓度对应的 I列 Response≥10；重复最高浓度注射全部需达标。','各报告最高浓度Response均<10RU时，判定无结合，必须按最高浓度1000nM报告保留全部对应数据和曲线，不因KD或残差条件删除。缺失Response不判无结合。','无结合行在Kinetic Snapshot、Kinetic Tables和结果汇总中明确标记；保留的原拟合参数不视为合格拟合。','最高浓度≥10×KD(M列)，且 0≤Res sd(Q列)<10%×Rmax(O列)，KD和Rmax必须>0。','多份通过时选最高浓度最低者；只有1000nM通过时自然只考虑该报告。','筛选明细记录每份候选的结果；缺少分子的报告不产生候选。','未沿用原始整板总览图，避免与混合筛选结果不一致。','源文件保持不变；兼容原模板短于8位的ARGB颜色编码。']:
        s.append([text])
    s.column_dimensions['A'].width=110
    output.parent.mkdir(parents=True,exist_ok=True)
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=output.parent);os.close(fd)
    try:out.save(tmp);os.replace(tmp,output)
    finally:
        if os.path.exists(tmp):os.unlink(tmp)
    counts=defaultdict(int)
    for r,f in chosen.values():counts[r['path'].name]+=1
    # Reopen so image streams consumed by the merged output cannot affect copies.
    formatted = output.parent / (output.stem + '_排版副本')
    formatted.mkdir(exist_ok=True)
    for index, path in enumerate(paths, 1):
        w = load(path); sheet = w['Kinetic Snapshot']
        sheet.column_dimensions['R'].width = (560-5)/7
        for im in sheet._images:
            if not hasattr(im.anchor, '_from') or im.anchor._from.col != 17: continue
            rr = im.anchor._from.row
            scale = min(544/im.width, 164/im.height)
            width, height = im.width*scale, im.height*scale
            im.anchor = OneCellAnchor(_from=AnchorMarker(col=17,row=rr,colOff=int((560-width)/2*9525),rowOff=int((180-height)/2*9525)),ext=XDRPositiveSize2D(int(width*9525),int(height*9525)))
            sheet.row_dimensions[rr+1].height = 135
        w.save(formatted / f'{index}_{path.stem}_排版.xlsx')
    return dict(molecules=len(allkeys),selected=len(chosen),binding_selected=len(chosen)-len(nonbinding),no_binding=len(nonbinding),excluded=len(allkeys)-len(chosen),sources=dict(counts))

if __name__=='__main__':
    try:
        result=process(sys.argv[2:],sys.argv[1])
        Path(str(sys.argv[1])+'.log.txt').write_text('处理完成\n'+json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
        print(json.dumps(result,ensure_ascii=True))
    except Exception as e:
        import traceback
        if len(sys.argv)>1:Path(str(sys.argv[1])+'.log.txt').write_text(traceback.format_exc(),encoding='utf-8')
        print(str(e),file=sys.stderr);sys.exit(1)
