import tempfile, unittest, io
from pathlib import Path
from PIL import Image as PILImage
import openpyxl
from openpyxl.drawing.image import Image
from processor import process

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
            if source is not None:self.assertEqual(result['sources'],{f'{source}.xlsx':1})
            self.assertEqual(before,[p.read_bytes() for p in paths])
            w=openpyxl.load_workbook(root/'output.xlsx');s=w['Kinetic Snapshot']
            self.assertEqual(len(s._images),expected)
            if expected:
                self.assertEqual(s._images[0].anchor._from.row,1)
                self.assertEqual(s.row_dimensions[2].height,135)
            self.assertEqual(len(list((root/'output_排版副本').glob('*.xlsx'))),3)

    def test_lowest_concentration_and_equality(self):
        self.run_case([(1e-7,10,1e-8,9,100),(3e-7,20,1e-8,9,100),(1e-6,30,1e-8,9,100)],1,0)
    def test_only_1000_response_passes(self):
        self.run_case([(1e-7,9,1e-8,9,100),(3e-7,9.9,1e-8,9,100),(1e-6,10,1e-8,9,100)],1,2)
    def test_sd_boundary_strict(self):
        self.run_case([(1e-7,20,1e-8,10,100),(3e-7,20,1e-8,11,100),(1e-6,20,1e-8,12,100)],0)
    def test_kd_failure_and_invalid(self):
        self.run_case([(1e-7,20,2e-8,9,100),(3e-7,20,'N/A',9,100),(1e-6,20,1e-8,9,100)],1,2)
    def test_all_response_low(self):
        self.run_case([(1e-7,9,1e-8,9,100),(3e-7,9,1e-8,9,100),(1e-6,9,1e-8,9,100)],0)
    def test_input_guard(self):
        with self.assertRaises(ValueError):process(['a','a','b'],'out.xlsx')

if __name__=='__main__':unittest.main()
