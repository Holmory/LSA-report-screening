import zipfile
import tempfile, unittest, io
from pathlib import Path
from PIL import Image as PILImage
import openpyxl
from openpyxl.drawing.image import Image
from processor import process, read

class ScreeningTests(unittest.TestCase):
    def fixtures(self,root,values):
        pic=root/'pic.png';PILImage.new('RGB',(180,70),'white').save(pic)
        paths=[]
        for i,(c,response,kd,sd,rmax) in enumerate(values):
            w=openpyxl.Workbook();w.remove(w.active)
            s=w.create_sheet('Kinetic Snapshot');s.append(['ROI','Bay','Position','Ligand Name','Link Group','Ligand Set','Analyte Set Name','Flagged Data','ka','err','kd','err','KD (M)','err','Rmax','err','Res sd','Fits'])
            s.append(['1',3,'A01','molecule','Link Group 1','Set 1','Analyte 1','None',1,0,1,0,kd,0,rmax,0,sd]);s.add_image(Image(io.BytesIO(pic.read_bytes())),'R2')
            s=w.create_sheet('Kinetic Tables')
            for _ in range(5):s.append(['header'])
            s.append([None,'1','molecule','Set 1',1,0,1,0,kd,0,rmax,0,sd])
            s=w.create_sheet('Report Point Analyte');s.append(['Analyte Data']);s.append(['']);s.append(['ROI','Bay','Position','Ligand Name','Inj#','Analyte','Conc','Link Group','RU'])
            s.append(['1',3,'A01','molecule',1,'HLA-G',c,1,response])
            s=w.create_sheet('Report Point Immobilization');s.append(['Immobilization data']);s.append(['']);s.append(['ROI','Ligand','Track','Link Group'])
            s.append(['1','molecule',1,1]);p=root/f'{i}.xlsx';w.save(p);paths.append(p)
        return paths

    def run_case(self,values,expected,source=None):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td);paths=self.fixtures(root,values)
            before=[p.read_bytes() for p in paths]
            result=process(paths,root/'output.xlsx')
            self.assertEqual(result['selected'],expected)
            self.assertEqual(result['excluded'],0)
            self.assertEqual(result['count_check'],'通过')
            if source is not None:self.assertEqual(result['sources'],{f'{source}.xlsx':1})
            self.assertEqual(before,[p.read_bytes() for p in paths])
            w=openpyxl.load_workbook(root/'output.xlsx');s=w['Kinetic Snapshot']
            self.assertEqual(len(s._images), expected)
            self.assertEqual(s.row_dimensions[2].height,135)
            self.assertFalse((root/'output_排版副本').exists())
            self.assertCurve(root/'output.xlsx', 'R2', (root/'pic.png').read_bytes())

    def assertCurve(self, path, address, expected):
        sheet = openpyxl.load_workbook(path)['Kinetic Snapshot']
        cell = sheet[address]
        self.assertIsNone(cell.value)
        matches = [im for im in sheet._images
                   if (im.anchor._from.row, im.anchor._from.col) == (cell.row-1, cell.column-1)]
        self.assertEqual(len(matches), 1)
        self.assertEqual(matches[0]._data(), expected)

    def test_sort_filter_range_and_image_identity(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,20,1e-8,9,100) for c in (1e-7,3e-7,1e-6)])
            buf = io.BytesIO()
            PILImage.new('RGB',(40,20),'blue').save(buf,'PNG')
            for path in paths:
                book = openpyxl.load_workbook(path)
                for sheet in book:
                    row = [c.value for c in sheet[sheet.max_row]]
                    row[0 if sheet.title != 'Kinetic Tables' else 1] = '2'
                    if sheet.title in ('Kinetic Snapshot','Report Point Analyte'):
                        row[2] = 'A02'
                    sheet.append(row)
                book['Kinetic Snapshot'].add_image(Image(io.BytesIO(buf.getvalue())), 'R3')
                book.save(path)
            out = root/'result.xlsx'
            process(paths, out)
            sheet = openpyxl.load_workbook(out)['Kinetic Snapshot']
            self.assertEqual(sheet.auto_filter.ref, 'A1:T3')
            self.assertCurve(out, 'R2', (root/'pic.png').read_bytes())
            self.assertCurve(out, 'R3', buf.getvalue())

    def test_excel2021_compatibility(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,20,1e-8,9,100) for c in (1e-7,3e-7,1e-6)])
            before = [p.read_bytes() for p in paths]
            output = root/'compat.xlsx'
            process(paths, output)
            self.assertEqual(before, [p.read_bytes() for p in paths])
            with zipfile.ZipFile(output) as z:
                self.assertFalse(any(n.startswith(('xl/richData/', 'xl/metadata.xml'))
                                     for n in z.namelist()))
            sheet = openpyxl.load_workbook(output)['Kinetic Snapshot']
            self.assertIsNone(sheet['R2'].value)
            image, = sheet._images
            self.assertEqual(image._data(), (root/'pic.png').read_bytes())
            anchor = image.anchor
            self.assertEqual(anchor.editAs, 'twoCell')
            for point in (anchor._from, anchor.to):
                self.assertEqual((point.row, point.col), (1, 17))
            self.assertLess(anchor._from.rowOff, anchor.to.rowOff)
            self.assertLess(anchor._from.colOff, anchor.to.colOff)

    def test_duplicate_range_with_unique_winner(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,20,1e-8,9,100) for c in (1e-7,3e-7,3e-7)])
            with self.assertRaisesRegex(ValueError,'最高浓度重复'):
                process(paths,root/'output.xlsx')

    def test_duplicate_fallback_is_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,1,1e-8,9,100) for c in (1e-7,1e-6,1e-6)])
            with self.assertRaisesRegex(ValueError,'仅有一份'):
                process(paths,root/'output.xlsx')

    def test_kinetic_score_calculation(self):
        from processor import kinetic_score
        self.assertEqual(kinetic_score(10000, 1e-7, .009), 3)
        self.assertLess(kinetic_score(10000, 1e-7, .00233), 1)
        self.assertGreater(kinetic_score(10000, 1e-7, .00234), 1)
        self.assertIsNone(kinetic_score(None, 1e-7, .005))
        self.assertIsNone(kinetic_score(10000, 1e-7, -1))

    def test_kinetic_switches_source_and_ignores_equilibrium_kd(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,20,kd,9,100) for c,kd in
                                         [(1e-7,1e-8),(3e-7,'N/A'),(1e-6,1e-8)]])
            for path, off in zip(paths, [.002, .007, .001]):
                w = openpyxl.load_workbook(path)
                s = w['Kinetic Snapshot']
                s['I1'],s['K1'] = 'ka (M-1s-1)', 'kd (s-1)'
                s['J1'],s['L1'] = 'ka (M-1s-1) Error', 'kd (s-1) Error'
                s['I2'],s['K2'] = '1e4', off
                w.save(path)
            order = list(range(1,19))
            order[8],order[10] = order[10],order[8]
            self.reorder_snapshot(paths[1], order)
            out = root/'new.xlsx'
            result = process(paths, out, kinetic=True)
            self.assertEqual(result['sources'], {'1.xlsx':1})
            w = openpyxl.load_workbook(out)
            self.assertEqual(w['结果汇总']['N2'].value, 3)
            self.assertEqual(w['版本对比']['D2'].value, '来源变化')
            self.assertEqual(w['版本对比']['G2'].value, '0.xlsx')

    def test_kinetic_no_upper_limit(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,20,1e-8,9,100) for c in (1e-7,3e-7,1e-6)])
            output = root/'new.xlsx'
            result = process(paths, output, kinetic=True)
            self.assertEqual(result['sources'], {'0.xlsx':1})
            self.assertEqual(result['binding_selected'], 1)
            sheet = openpyxl.load_workbook(output)['筛选明细']
            self.assertGreater(sheet['N2'].value, 3)
            self.assertEqual(sheet['J2'].value, '入选')

    def test_kinetic_lower_limit_inclusive(self):
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,20,1e-8,9,100) for c in (1e-7,3e-7,1e-6)])
            with patch('processor.kinetic_score', side_effect=[0.999999, 1, 4]):
                result = process(paths, root/'new.xlsx', kinetic=True)
            self.assertEqual(result['sources'], {'1.xlsx':1})

    def test_kinetic_missing_rate_fallback(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            paths = self.fixtures(root, [(c,20,1e-8,9,100) for c in (1e-7,3e-7,1e-6)])
            for path in paths:
                w = openpyxl.load_workbook(path)
                w['Kinetic Snapshot']['K2'] = 'N/A'
                w.save(path)
            out = root/'new.xlsx'
            result = process(paths, out, kinetic=True)
            self.assertEqual(result['failed_fit_retained'], 1)
            self.assertEqual(result['sources'], {'2.xlsx':1})
            self.assertIn('无效',openpyxl.load_workbook(out)['筛选明细']['K2'].value)

    def test_lowest_concentration_and_equality(self):
        self.run_case([(1e-7,10,1e-8,9,100),(3e-7,20,1e-8,9,100),(1e-6,30,1e-8,9,100)],1,0)
    def test_only_1000_response_passes(self):
        self.run_case([(1e-7,9,1e-8,9,100),(3e-7,9.9,1e-8,9,100),(1e-6,10,1e-8,9,100)],1,2)
    def test_sd_boundary_strict(self):
        self.run_case([(1e-7,20,1e-8,10,100),(3e-7,20,1e-8,11,100),(1e-6,20,1e-8,12,100)],1,2)
    def test_kd_failure_and_invalid(self):
        self.run_case([(1e-7,20,2e-8,9,100),(3e-7,20,'N/A',9,100),(1e-6,20,1e-8,9,100)],1,2)
    def test_all_response_low(self):
        self.run_case([(1e-7,9,1e-8,9,100),(3e-7,9,1e-8,9,100),(1e-6,9,1e-8,9,100)],1,2)
    def test_nonbinding_keeps_invalid_fit_and_marks_report(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,1,1e-8,9,100),(3e-7,2,1e-8,9,100),(1.0000000000000002e-6,-1,'N/A','N/A','N/A')])
            result=process(paths,root/'out.xlsx')
            self.assertEqual(result['no_binding'],1)
            self.assertEqual(result['binding_selected'],0)
            self.assertEqual(result['excluded'],0)
            w=openpyxl.load_workbook(root/'out.xlsx')
            self.assertEqual(w['Kinetic Snapshot']['S2'].value,'无结合')
            self.assertEqual(w['Kinetic Snapshot']['T2'].value,'2.xlsx')
            self.assertEqual(w['Kinetic Snapshot']['M2'].value,'N/A')
            self.assertEqual(w['Kinetic Tables']['N6'].value,'无结合')
            self.assertEqual(w['结果汇总']['D2'].value,'无结合')
            self.assertCurve(root/'out.xlsx', 'R2', (root/'pic.png').read_bytes())
            self.assertIn('保留（无结合）',[r[9] for r in w['筛选明细'].iter_rows(min_row=2,values_only=True)])

    def test_missing_response_is_not_nonbinding(self):
        self.run_case([(1e-7,1,1e-8,9,100),(3e-7,2,1e-8,9,100),(1e-6,None,1e-8,9,100)],1,2)

    def reorder_snapshot(self,path,order,shift=0):
        w=openpyxl.load_workbook(path);s=w['Kinetic Snapshot']
        values=list(s.values)
        for rr,row in enumerate(values,1):
            for col,oldcol in enumerate(order,1):s.cell(rr,col,row[oldcol-1])
        for im in s._images:
            im.anchor._from.col=order.index(im.anchor._from.col+1)
            im.anchor._from.row+=shift
        if shift:s.insert_rows(1,shift)
        w.save(path)

    def test_kd_different_column_rows_and_mixed_layout_alignment(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,20,2e-8,9,100),(3e-7,20,1e-8,9,100),(1e-6,20,1e-8,9,100)])
            self.reorder_snapshot(paths[1],list(range(1,9))+[13,14,15,16,17,18,9,10,11,12],3)
            w=openpyxl.load_workbook(paths[1]);w['Kinetic Snapshot']['I4']='  kd \n（ M ） ';w.save(paths[1])
            r=read(paths[1]);self.assertEqual(r['schema']['cols']['kd'],9)
            self.assertEqual(next(iter(r['fits'].values()))['kd'],1e-8)
            result=process(paths,root/'output.xlsx')
            self.assertEqual(result['sources'],{'1.xlsx':1})
            s=openpyxl.load_workbook(root/'output.xlsx')['Kinetic Snapshot']
            self.assertEqual(s['M2'].value,1e-8)
            self.assertEqual(s['O2'].value,100)
            self.assertEqual(s['Q2'].value,9)
            self.assertEqual(s['T2'].value,'1.xlsx')
            self.assertCurve(root/'output.xlsx', 'R2', (root/'pic.png').read_bytes())

    def test_first_report_kd_moved(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,20,1e-8,9,100),(3e-7,20,1e-8,9,100),(1e-6,20,1e-8,9,100)])
            order=list(range(1,19));order[8],order[12]=order[12],order[8]
            self.reorder_snapshot(paths[0],order)
            result=process(paths,root/'output.xlsx')
            self.assertEqual(result['sources'],{'0.xlsx':1})
            s=openpyxl.load_workbook(root/'output.xlsx')['Kinetic Snapshot']
            self.assertEqual(s['I1'].value,'KD (M)')
            self.assertEqual(s['I2'].value,1e-8)
            self.assertEqual(s['M2'].value,1)

    def test_fallback_keeps_failed_fit_and_reason(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,20,2e-8,9,100),(3e-7,20,1e-7,9,100),(1e-6,20,'N/A',12,100)])
            result=process(paths,root/'output.xlsx')
            self.assertEqual(result['failed_fit_retained'],1)
            self.assertEqual(result['binding_selected'],0)
            self.assertEqual(result['excluded'],0)
            s=openpyxl.load_workbook(root/'output.xlsx')
            self.assertEqual(s['Kinetic Snapshot']['T2'].value,'2.xlsx')
            self.assertEqual(s['Kinetic Snapshot']['S2'].value,'拟合未通过（1000nM保留）')
            self.assertEqual(s['Kinetic Snapshot']['M2'].value,'N/A')
            self.assertEqual(s['Kinetic Tables']['N6'].value,'拟合未通过（1000nM保留）')
            self.assertEqual(s['结果汇总']['D2'].value,'拟合未通过（1000nM保留）')
            self.assertIn('保留（拟合未通过）',[r[9] for r in s['筛选明细'].iter_rows(min_row=2,values_only=True)])

    def test_missing_1000_fallback_reports_error(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,20,2e-8,9,100),(3e-7,20,1e-7,9,100),(5e-7,20,'N/A',12,100)])
            with self.assertRaisesRegex(ValueError,'1000nM'):
                process(paths,root/'output.xlsx')
            self.assertFalse((root/'output.xlsx').exists())

    def test_kd_header_does_not_match_dissociation_rate_or_error(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,20,1e-8,9,100)]*3)
            w=openpyxl.load_workbook(paths[0]);s=w['Kinetic Snapshot']
            s['M1']='KD (M) Error';s['K1']='kd (s-1)';w.save(paths[0])
            with self.assertRaisesRegex(ValueError,'未找到KD'):
                read(paths[0])

    def test_mismatched_samples_stop_instead_of_silent_loss(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,20,1e-8,9,100),(3e-7,20,1e-8,9,100),(1e-6,20,1e-8,9,100)])
            w=openpyxl.load_workbook(paths[1]);w['Kinetic Snapshot']['D2']='different';w['Report Point Analyte']['D4']='different';w.save(paths[1])
            with self.assertRaisesRegex(ValueError,'样品集合'):
                process(paths,root/'output.xlsx')
            self.assertFalse((root/'output.xlsx').exists())

    def test_count_check_in_output(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            paths=self.fixtures(root,[(1e-7,20,1e-8,11,100),(3e-7,20,1e-8,11,100),(1e-6,20,1e-8,11,100)])
            result=process(paths,root/'output.xlsx')
            self.assertEqual(result['molecules'],result['selected'])
            w=openpyxl.load_workbook(root/'output.xlsx')
            self.assertEqual(w['数量核对']['B5'].value,1)
            self.assertEqual(w['数量核对']['C5'].value,'与三份原报告一致，每个样品一条结果')

    def test_input_guard(self):
        with self.assertRaises(ValueError):process(['a','a','b'],'out.xlsx')

if __name__=='__main__':unittest.main()
