"""LSA screening: concentrations are always in M; source workbooks are never modified."""
import copy, io, math, re, sys, zipfile, json, os, tempfile
from pathlib import Path
from decimal import Decimal
from collections import Counter
from collections import defaultdict
import openpyxl

from openpyxl.styles import Font, Alignment

VERSION = "1.3.2"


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


def header_token(value):
    text = str(value or '').strip()
    # Bare KD is equilibrium affinity, while kd is the dissociation rate.
    if text == 'KD': return 'kdm'
    return re.sub(r'[^a-z0-9]', '', text.casefold())


def snapshot_schema(sheet, kinetic=False):
    for row in sheet.iter_rows(max_row=min(sheet.max_row, 30)):
        kd_cells = [c for c in row if header_token(c.value) == 'kdm']
        if not kd_cells: continue
        if len(kd_cells) != 1:
            raise ValueError('Kinetic Snapshot: 找到多个KD(M)表头，无法唯一识别')
        cols = {}
        aliases = {'roi': {'roi'}, 'bay': {'bay'}, 'position': {'position'},
                   'ligand': {'ligandname'}, 'kd': {'kdm'},
                   'rmax': {'rmax', 'rmaxru'}, 'sd': {'ressd', 'ressdru'},
                   'fits': {'fits'}}
        if kinetic:
            aliases.update(ka={'ka', 'kam1s1'}, koff={'kd', 'kds1'})
        for field, names in aliases.items():
            matches = [c.column for c in row if header_token(c.value) in names]
            if len(matches) != 1:
                raise ValueError(f'Kinetic Snapshot 第{row[0].row}行: {field} 表头缺失或不唯一')
            cols[field] = matches[0]
        # Occurrence numbers preserve repeated headings such as Error.
        counts = defaultdict(int); headers = {}
        for c in row:
            token = header_token(c.value)
            if not token: continue
            counts[token] += 1
            headers[(token, counts[token])] = c.column
        return dict(row=row[0].row, cols=cols, headers=headers)
    raise ValueError('Kinetic Snapshot 前30行未找到KD(M)表头（兼容空格、换行、大小写及全角括号）；请确认KD单位为M')


def snapshot_key(row, cols):
    return tuple(str(row[cols[f]-1].value or '').strip() for f in ('bay','position','ligand'))


def kinetic_score(ka, concentration, koff):
    if ka is None or koff is None or ka < 0 or koff < 0:
        return None
    # Compare before rounding for display, including both endpoints.
    a, c, d = map(lambda n: Decimal(str(n)), (ka, concentration, koff))
    return (a * c + d) * 300


def read(path, kinetic=False):
    w = load(path)
    for name in ('Kinetic Snapshot','Kinetic Tables','Report Point Analyte','Report Point Immobilization'):
        if name not in w: raise ValueError(f'{Path(path).name}: 缺少工作表 {name}')
    s = w['Kinetic Snapshot']; a = w['Report Point Analyte']
    schema = snapshot_schema(s, kinetic); cols = schema['cols']
    if header_token(a['G3'].value) != 'conc' or header_token(a['I3'].value) != 'ru':
        raise ValueError(f'{Path(path).name}: 表头不符合提供的 LSA 模板')
    points = defaultdict(list)
    for row in a.iter_rows(min_row=4):
        if row[3].value: points[key(row)].append(row)
    fits = {}
    for row in s.iter_rows(min_row=schema['row']+1):
        if not row[cols['ligand']-1].value: continue
        k = snapshot_key(row, cols)
        if k in fits: raise ValueError(f'{path}: 重复分子/位置 {k}')
        rs = points.get(k, [])
        cs = [num(r[6].value) for r in rs]
        if not rs or any(c is None or c <= 0 for c in cs):
            raise ValueError(f'{path}: {k} 缺少有效浓度')
        cmax = max(cs)
        responses = [num(r[8].value) for r,c in zip(rs,cs) if math.isclose(c,cmax,rel_tol=1e-9)]
        # Multiple injections at maximum concentration must all meet the threshold.
        response = min(responses) if responses and all(v is not None for v in responses) else None
        kd, rmax, sd = (num(row[cols[field]-1].value) for field in ('kd','rmax','sd'))
        reasons = []
        if response is None or response < 10: reasons.append('最高浓度 Response<10 或缺失')
        if rmax is None or rmax <= 0 or sd is None or sd < 0 or sd >= .1*rmax: reasons.append('Res sd≥10%×Rmax 或参数无效')
        common = reasons.copy()
        if kd is None or kd <= 0 or cmax < 10*kd:
            reasons.append('最高浓度<10×KD 或 KD无效')
        baseline = reasons
        rates = []
        if kinetic:
            ka, koff = (num(row[cols[field]-1].value) for field in ('ka','koff'))
            score = kinetic_score(ka, cmax, koff)
            rates = [ka, koff, score]
            reasons = common.copy()
            if score is None:
                reasons.append('ka 或 kd 缺失、无效或为负')
            elif not 1 <= score <= 3:
                reasons.append('(ka×C+kd)×300 ' + ('小于 1' if score < 1 else '大于 3'))
        fits[k] = dict(baseline=baseline, rates=rates, row=row[0].row, roi=row[cols['roi']-1].value, cmax=cmax, response=response,kd=kd,rmax=rmax,sd=sd,reasons=reasons)
    return dict(path=Path(path),w=w,fits=fits,points=points,schema=schema)


def copycell(c, d):
    d.value = c.value
    if c.has_style:
        for attr in ('font','fill','border','alignment','protection'):
            setattr(d,attr,copy.copy(getattr(c,attr)))
    d.number_format = c.number_format
    if c.hyperlink: d._hyperlink=copy.copy(c.hyperlink)
    if c.comment: d.comment=copy.copy(c.comment)


def copyrow(src, sr, dst, dr):
    for row in src.iter_rows(min_row=sr,max_row=sr):
        for c in row: copycell(c, dst.cell(dr,c.column))
    dst.row_dimensions[dr].height=src.row_dimensions[sr].height


def curve_bytes(src, row, column):
    matches = [im for im in src._images if hasattr(im.anchor, '_from')
               and (im.anchor._from.row, im.anchor._from.col) == (row-1, column-1)]
    if len(matches) != 1:
        raise ValueError(f'{src.title} 第{row}行曲线数量异常: {len(matches)}')
    return matches[0]._data()


def save_excel2021(book, curves, path):
    """Place each ordinary drawing wholly inside its Fits cell."""
    from openpyxl.drawing.image import Image
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    from openpyxl.utils.units import pixels_to_EMU

    sheet = book['Kinetic Snapshot']
    for address, data in curves.items():
        cell = sheet[address]
        cell.value = None
        image = Image(io.BytesIO(data))
        scale = min(536 / image.width, 164 / image.height)
        width, height = image.width * scale, image.height * scale
        left, top = (555 - width) / 2, (180 - height) / 2

        def marker(x, y):
            return AnchorMarker(col=cell.column-1, row=cell.row-1,
                                colOff=pixels_to_EMU(x), rowOff=pixels_to_EMU(y))

        image.anchor = TwoCellAnchor(editAs="twoCell", _from=marker(left, top),
                                     to=marker(left + width, top + height))
        sheet.add_image(image)
    book.save(path)


def select_fit(k, candidates, rule):
    valid=[(r,f) for r,f in candidates if not f[rule]]
    all_low = all(f['response'] is not None and f['response'] < 10 for r,f in candidates)
    if valid:
        cmin=min(f['cmax'] for r,f in valid)
        best=[(r,f) for r,f in valid if math.isclose(f['cmax'],cmin,rel_tol=1e-9)]
        if len(best)>1: raise ValueError(f'{k}: 多份合格报告最高浓度相同，无法唯一选择')
        return best[0], '拟合合格'
    else:
        high = [(r,f) for r,f in candidates if math.isclose(f['cmax'], 1e-6, rel_tol=1e-9)]
        if len(high) != 1:
            raise ValueError(f'{k}: 无合格拟合，需有且仅有一份最高浓度1000nM报告以保留结果')
        return high[0], '无结合' if all_low else '拟合未通过（1000nM保留）'


def add_comparison(book, rows):
    sheet = book.create_sheet('版本对比')
    sheet.append(['Bay','Position','Ligand Name','差异','原版结论','300s 结论','原版来源','300s 来源',
                  '原来源 300s 值','新来源 300s 值','原来源按新规判定','新来源按原规判定'])
    counts = Counter(row[3] for row in rows)
    for row in sorted(rows, key=lambda r: r[3] == '一致'):
        sheet.append(row)
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = 'D2'
    for col, width in zip('ABCDEFGHIJKL', [9,12,32,20,32,32,22,22,20,20,55,55]):
        sheet.column_dimensions[col].width = width
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = openpyxl.styles.PatternFill('solid', fgColor='204665')
    for cell in sheet['D'][1:]:
        if cell.value != '一致':
            cell.fill = openpyxl.styles.PatternFill('solid', fgColor='FFE3AA')
    summary = book['数量核对']
    for label in ['结论变化','来源变化','结论和来源变化','一致']:
        summary.append(['版本对比 · '+label, counts[label], '互斥分类'])


def process(paths, output, *, kinetic=False):
    paths=[Path(p).resolve() for p in paths];output=Path(output).resolve()
    if len(paths)!=3 or len(set(paths))!=3: raise ValueError('请选择三份不同的报告')
    if output in paths: raise ValueError('输出不能覆盖输入报告')
    reports=[read(p, kinetic) for p in paths]
    comparison = []
    extra = ['ka (M⁻¹s⁻¹)', 'kd (s⁻¹)', '(ka×C+kd)×300'] if kinetic else []
    reference = set(reports[0]['fits'])
    if not reference: raise ValueError('输入报告没有可识别的样品')
    for report in reports[1:]:
        actual = set(report['fits'])
        if actual != reference:
            missing = sorted(reference - actual); extra = sorted(actual - reference)
            raise ValueError(f'{report["path"].name}: 样品集合与{reports[0]["path"].name}不一致；缺少{len(missing)}个{missing[:5]}；多出{len(extra)}个{extra[:5]}。请提供样品一致的三份报告')
    allkeys=list(reports[0]['fits'])
    chosen={}; audit=[]; nonbinding=set(); failed_fit=set()
    for k in allkeys:
        candidates=[(r,r['fits'][k]) for r in reports if k in r['fits']]
        chosen[k], status = select_fit(k, candidates, 'reasons')
        if status == '无结合':
            nonbinding.add(k)
        elif status != '拟合合格':
            failed_fit.add(k)
        maxima = sorted(f['cmax'] for _, f in candidates)
        if any(math.isclose(a,b,rel_tol=1e-9) for a,b in zip(maxima,maxima[1:])):
            raise ValueError(f'{k}: 最高浓度重复，请选择三份不同浓度范围的报告')
        if kinetic:
            old, old_status = select_fit(k, candidates, 'baseline')
            new = chosen[k]
            changes = []
            if old_status != status:
                changes.append('结论')
            if old[0] is not new[0]:
                changes.append('来源')
            comparison.append([*k, '和'.join(changes)+'变化' if changes else '一致',
                               old_status, status, old[0]['path'].name, new[0]['path'].name,
                               old[1]['rates'][2], new[1]['rates'][2],
                               '；'.join(old[1]['reasons']) or '通过',
                               '；'.join(new[1]['baseline']) or '通过'])
        for r,f in candidates:
            selected=k in chosen and chosen[k][0] is r
            status = ('保留（无结合）' if k in nonbinding else '保留（拟合未通过）' if k in failed_fit else '入选') if selected else '淘汰'
            reason = '；'.join(f['reasons']) if f['reasons'] else ('' if selected else '已有更低浓度合格报告')
            if selected and k in nonbinding:
                reason = '无结合：按1000nM报告保留原数据和曲线；原拟合参数不视为合格拟合。' + reason
            if selected and k in failed_fit:
                reason = '无合格拟合：按1000nM报告保留原数据和曲线；不视为合格拟合。' + reason
            audit.append([*k,r['path'].name,f['cmax'],f['response'],f['kd'],f['rmax'],f['sd'],status,reason,*f['rates']])
    if set(chosen) != reference:
        raise ValueError('样品完整性核对失败：输出样品与输入不一致，未生成报告')

    def conclusion(k):
        return '无结合' if k in nonbinding else '拟合未通过（1000nM保留）' if k in failed_fit else '拟合合格'

    # Merge columns by heading so different KD positions cannot mislabel values.
    curves = {}
    snapshot_headers = {}
    for report in reports:
        for token, col in report['schema']['headers'].items():
            snapshot_headers.setdefault(token, (report, col))
    dest_headers = {token: i for i, token in enumerate(snapshot_headers, 1)}
    fits_col = dest_headers[('fits', 1)]
    status_col = len(dest_headers) + 1
    out=openpyxl.Workbook();out.remove(out.active)
    headers={'Kinetic Snapshot':1,'Kinetic Tables':5,'Report Point Analyte':3,'Report Point Immobilization':3}
    for name,h in headers.items():
        dst=out.create_sheet(name);src=reports[0]['w'][name]
        for col,dim in src.column_dimensions.items(): dst.column_dimensions[col]=copy.copy(dim)
        if name=='Kinetic Snapshot':
            for token,(report,col) in snapshot_headers.items():
                cell=report['w'][name].cell(report['schema']['row'],col)
                copycell(cell,dst.cell(1,dest_headers[token]))
        else:
            for rr in range(1,h+1): copyrow(src,rr,dst,rr)
        for merged in src.merged_cells.ranges:
            if name!='Kinetic Snapshot' and merged.max_row<=h: dst.merge_cells(str(merged))
        dst.freeze_panes=f'A{h+1}'
        if name=='Kinetic Snapshot':
            dst.column_dimensions[openpyxl.utils.get_column_letter(fits_col)].width=(560-5)/7
            dst.cell(1,status_col,'结论'); dst.cell(1,status_col+1,'来源报告')
            dst.column_dimensions[openpyxl.utils.get_column_letter(status_col)].width=32
            dst.column_dimensions[openpyxl.utils.get_column_letter(status_col+1)].width=30
        if name=='Kinetic Tables':
            dst.cell(h,14,'结论'); dst.cell(h,15,'来源报告')
            dst.column_dimensions['N'].width=22; dst.column_dimensions['O'].width=30
        dr=h+1
        for k,(r,f) in chosen.items():
            src=r['w'][name]
            if name=='Kinetic Snapshot': rows=[f['row']]
            elif name=='Report Point Analyte': rows=[row[0].row for row in r['points'][k]]
            elif name=='Kinetic Tables':
                rows=[row[0].row for row in src.iter_rows(min_row=6) if str(row[1].value)==str(f['roi']) and str(row[2].value)==k[2]]
            else: rows=[row[0].row for row in src.iter_rows(min_row=4) if str(row[0].value)==str(f['roi']) and str(row[1].value)==k[2]]
            if not rows: raise ValueError(f'{r["path"].name}: {name} 缺少 {k} 的对应数据')
            for rr in rows:
                if name=='Kinetic Snapshot':
                    for token,col in r['schema']['headers'].items():
                        copycell(src.cell(rr,col),dst.cell(dr,dest_headers[token]))
                    cell = dst.cell(dr, fits_col)
                    curves[cell.coordinate] = curve_bytes(src, rr, r['schema']['cols']['fits'])
                    dst.row_dimensions[dr].height = 135
                    dst.cell(dr,status_col,conclusion(k))
                    dst.cell(dr,status_col+1,r['path'].name)
                else:
                    copyrow(src,rr,dst,dr)
                if name=='Kinetic Tables':
                    dst.cell(dr,14,conclusion(k))
                    dst.cell(dr,15,r['path'].name)
                dr+=1
        if name == 'Kinetic Snapshot':
            dst.auto_filter.ref = dst.dimensions
    # The original Kinetic Array is a whole-run overview image and cannot represent a mixed-source selection.
    s=out.create_sheet('Kinetic Array',1);s['A1']='混合报告不沿用原始整板总览；各分子拟合曲线见 Kinetic Snapshot。'
    s=out.create_sheet('筛选明细');s.append(['Bay','Position','Ligand Name','来源报告','最高浓度(M)','Response(RU)','KD(M)','Rmax','Res sd','结果','原因',*extra])
    for row in audit:s.append(row)
    s.freeze_panes='A2';s.auto_filter.ref=s.dimensions
    for c in s[1]:c.font=Font(bold=True)
    for col in ('C','D','K'):s.column_dimensions[col].width=55
    for col in ('E','F','G','H','I'):s.column_dimensions[col].width=20
    s=out.create_sheet('结果汇总')
    s.append(['Bay','Position','Ligand Name','结论','来源报告','最高浓度(M)','Response(RU)','KD(M)','Rmax','Res sd','备注',*extra])
    for k,(r,f) in chosen.items():
        s.append([*k,conclusion(k),r['path'].name,f['cmax'],f['response'],f['kd'],f['rmax'],f['sd'], '按1000nM原结果汇报，不视为合格拟合' if k in nonbinding or k in failed_fit else '',*f['rates']])
    s.freeze_panes='A2'; s.auto_filter.ref=s.dimensions
    for col in ('C','E','K'): s.column_dimensions[col].width=55
    for col in ('D','F','G','H','I','J'): s.column_dimensions[col].width=20
    snapshot=out['Kinetic Snapshot']
    output_cols={f:dest_headers[(header_token(reports[0]['w']['Kinetic Snapshot'].cell(reports[0]['schema']['row'],reports[0]['schema']['cols'][f]).value),1)] for f in ('bay','position','ligand')}
    actual_keys=[snapshot_key(row,output_cols) for row in snapshot.iter_rows(min_row=2)]
    if len(actual_keys)!=len(reference) or set(actual_keys)!=reference:
        raise ValueError('导出样品完整性核对失败，未生成报告')
    s=out.create_sheet('数量核对')
    s.append(['核对对象','样品个数','样品集合核对'])
    for report in reports:
        s.append([report['path'].name,len(report['fits']),'一致'])
    s.append(['最终报告',len(actual_keys),'与三份原报告一致，每个样品一条结果'])
    s.append(['拟合合格',len(chosen)-len(nonbinding)-len(failed_fit),''])
    s.append(['无结合（1000nM保留）',len(nonbinding),''])
    s.append(['拟合未通过（1000nM保留）',len(failed_fit),''])
    s.column_dimensions['A'].width=45;s.column_dimensions['C'].width=55
    if kinetic:
        add_comparison(out, comparison)
        for title in ('筛选明细','结果汇总'):
            for col in 'LMN':
                out[title].column_dimensions[col].width = 23
    s=out.create_sheet('规则说明')
    mode = 'Excel 2021 兼容图片，随单元格移动和调整大小。排序请用结果汇总，避免曲线错位。'
    version = VERSION + ('-300s' if kinetic else '')
    rule = ('1 ≤ (ka×C+kd)×300 ≤ 3，C 为最高浓度(M)，ka 为 M⁻¹s⁻¹，kd 为 s⁻¹，KD 仅展示。'
            if kinetic else '最高浓度≥10×KD，KD必须>0。')
    for text in [f'v{version} {mode}','最高浓度从 Report Point Analyte G列读取，单位 M，不使用文件名。','按 Bay + Position + Ligand Name 匹配。','结合候选要求最高浓度对应的 I列 Response≥10；重复最高浓度注射全部需达标。','各报告最高浓度Response均<10RU时，判定无结合，必须按最高浓度1000nM报告保留全部对应数据和曲线，不因KD或残差条件删除。缺失Response不判无结合。','无结合行在Kinetic Snapshot、Kinetic Tables和结果汇总中明确标记；保留的原拟合参数不视为合格拟合。','在Kinetic Snapshot前30行检索KD(M)表头，不固定M列；Rmax、Res sd、Fits及分子标识也按表头识别；混合报告按表头对齐数据。',rule,'0≤Res sd<10%×Rmax，Rmax必须>0。','没有任何报告通过筛选时，按最高浓度1000nM报告保留原结果和曲线；区分无结合与拟合未通过，不删除分子。缺少1000nM报告时停止并提示。','多份通过时选最高浓度最低者；只有1000nM通过时自然只考虑该报告。','筛选明细记录每份候选的结果；缺少分子的报告不产生候选。','未沿用原始整板总览图，避免与混合筛选结果不一致。','三份输入报告的样品标识集合必须一致；最终报告样品数及标识集合必须与原报告完全一致，每个样品一条结果；数量核对页记录核对结果。','源文件保持不变；兼容原模板短于8位的ARGB颜色编码。']:
        s.append([text])
    s.column_dimensions['A'].width=110
    output.parent.mkdir(parents=True,exist_ok=True)
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=output.parent);os.close(fd)
    try:
        save_excel2021(out, curves, tmp)
        os.replace(tmp, output)
    finally:
        if os.path.exists(tmp):os.unlink(tmp)
    counts=defaultdict(int)
    for r,f in chosen.values():counts[r['path'].name]+=1
    return dict(molecules=len(allkeys),selected=len(chosen),binding_selected=len(chosen)-len(nonbinding)-len(failed_fit),no_binding=len(nonbinding),failed_fit_retained=len(failed_fit),count_check="通过",excluded=len(allkeys)-len(chosen),sources=dict(counts))

if __name__=='__main__':
    try:
        kinetic = sys.argv[-1] == '--300s'
        result = process(sys.argv[2:-1] if kinetic else sys.argv[2:], sys.argv[1], kinetic=kinetic)
        Path(str(sys.argv[1])+'.log.txt').write_text('处理完成\n'+json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
        print(json.dumps(result,ensure_ascii=True))
    except Exception as e:
        import traceback
        if len(sys.argv)>1:Path(str(sys.argv[1])+'.log.txt').write_text(traceback.format_exc(),encoding='utf-8')
        print(str(e),file=sys.stderr);sys.exit(1)
