"""Run from workspace root with python-pptx, Pillow, pypdf installed."""
import os, unittest, tempfile, subprocess, sys, json, shutil
from pathlib import Path
sys.dont_write_bytecode=True
sys.path.insert(0, str(Path('.tmp/libs').resolve()))
from pptx import Presentation
from pptx.util import Inches
from PIL import Image
tool = Path(os.getenv('TEST_TOOL','submission/scripts/ppt_tool.py')).resolve()

def build(folder, color='navy', notes='Explain controls'):
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[5])
    s.shapes.title.text='Control comparison'
    s.notes_slide.notes_text_frame.text=notes
    im=folder.parent/'logo.png'
    Image.new('RGB',(60,40),color).save(im)
    s.shapes.add_picture(str(im), Inches(1), Inches(2))
    t=s.shapes.add_table(2,2, Inches(3), Inches(2), Inches(5), Inches(2)).table
    for i,row in enumerate([['Method','Score'],['Control','94.6%']]):
        for j,c in enumerate(row): t.cell(i,j).text=c
    p.save(folder/'slides.pptx')

class V4(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory(dir='.tmp')
        self.addCleanup(temp.cleanup)
        self.base=Path(temp.name).resolve()
        self.i,self.o,self.w=[self.base/x for x in ['input','output','work']]
        for d in [self.i,self.o,self.w]: d.mkdir()
        build(self.o)
        self.case={'case_id':'local'}
        self.res=dict.fromkeys('evidence_map change_records sources uncertainty limits'.split(),[])
        self.res.update(case_id='local',deck={},mode='generate',rendering={},status='partial')
        self.path=self.o/'result.json'
    def runcli(self,cmd='audit',sync=False):
        (self.i/'case.json').write_text(json.dumps(self.case))
        self.original=json.dumps(self.res).encode()
        self.path.write_bytes(self.original)
        args=[sys.executable,str(tool),cmd,'--input',str(self.i),'--work',str(self.w)]
        if cmd=='audit': args+=['--output',str(self.o)]
        if sync: args.append('--sync-rendering')
        r=subprocess.run(args,capture_output=True,text=True,env=dict(os.environ,PATH='',PYTHONUTF8='1'))
        self.assertIn(r.returncode,[0,1],r.stderr)
        self.assertFalse(r.stderr.startswith('Traceback'),r.stderr)
        self.report=json.loads((self.w/(cmd+'_report.json')).read_text(encoding='utf8'))
        return r.returncode
    def test_closed(self):
        self.case['output_contract']={'properties':{'case_id':{},'optional':{}},'required':['case_id'],'additionalProperties':False}
        self.res={'case_id':'local'}
        self.assertEqual(self.runcli(sync=True),0)
        self.assertEqual(self.path.read_bytes(),self.original)
    def test_branches(self):
        self.case['output_contract']={'allOf':[{'required':['a']}],'oneOf':[{'required':['b']},{'required':['c']}]}
        self.runcli('inspect')
        self.assertEqual(self.report['required_contract_keys'],['a'])
    def test_optional(self):
        self.case['output_contract']={'properties':{'extra':{}}}
        self.assertEqual(self.runcli(),0)
    def test_name(self):
        self.case['output_filename']='final.pptx'
        self.assertEqual(self.runcli(),1)
        (self.o/'slides.pptx').rename(self.o/'final.pptx')
        self.assertEqual(self.runcli(),0)
    def test_false_success(self):
        self.res.update(status='success', rendering={'png_paths':'bad'})
        self.assertEqual(self.runcli(),1)
    def test_stale(self):
        self.res['rendering']={'checked':True,'pdf_path':'old.pdf','png_paths':['old.png']}
        self.assertEqual(self.runcli(sync=True),0)
        saved=json.loads(self.path.read_text(encoding='utf8'))
        self.assertIsNone(saved['rendering']['pdf_path'])
        self.assertFalse(saved['rendering']['checked'])
        self.assertEqual(saved['status'],'partial')
    def test_index(self):
        shutil.copy(self.o/'slides.pptx',self.i/'template.pptx')
        self.runcli('inspect')
        self.assertEqual(self.report['template_info']['layout_index'][0]['placeholders'][0]['idx'],0)
    def protect(self):
        self.case.update(starting_deck='starting.pptx',preserve_slides=[1])
        shutil.copy(self.o/'slides.pptx',self.i/'starting.pptx')
    def test_resave(self):
        self.protect()
        Presentation(self.i/'starting.pptx').save(self.o/'slides.pptx')
        self.assertEqual(self.runcli(),0)
    def test_image(self):
        self.protect()
        build(self.o,color='red')
        self.assertEqual(self.runcli(),1)
    def test_notes(self):
        self.protect()
        build(self.o,notes='changed')
        self.assertEqual(self.runcli(),1)
    def test_stale_files(self):
        dest=self.o/'preview'
        dest.mkdir()
        for n in ['preview.pdf','slide-01.png','keep.txt']: (dest/n).write_text('old')
        self.runcli(sync=True)
        self.assertEqual([p.name for p in dest.iterdir()],['keep.txt'])
        self.assertEqual(len(list(self.w.rglob('preview.pdf'))),1)
        self.case['output_contract']={'required':['case_id']}
        (dest/'preview.pdf').write_text('old')
        self.runcli(sync=True)
        self.assertFalse((dest/'preview.pdf').exists())
        self.assertEqual(self.path.read_bytes(),self.original)
    def test_corrupt(self):
        import zipfile
        with zipfile.ZipFile(self.o/'slides.pptx','a') as z:
            xml=z.read('ppt/slides/slide1.xml')
        with zipfile.ZipFile(self.o/'slides.pptx','w') as z: z.writestr('ppt/slides/slide1.xml',xml)
        self.assertEqual(self.runcli(),1)
    def test_render_roundtrip(self):
        import importlib.util
        from unittest.mock import patch
        spec=importlib.util.spec_from_file_location('ppttool',tool)
        mod=importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        from types import SimpleNamespace
        args=SimpleNamespace(input=self.i,output=self.o,work=self.w,sync_rendering=True)
        self.res['status']='success'
        self.path.write_text(json.dumps(self.res))
        (self.i/'case.json').write_text(json.dumps(self.case))
        def convert(cmd,**kwargs):
            if cmd[0]=='soffice':
                Image.new('RGB',(40,30),'white').save(Path(cmd[cmd.index('--outdir')+1])/'slides.pdf')
            else: Image.new('RGB',(40,30),'navy').save(cmd[-1]+'-1.png')
            return subprocess.CompletedProcess(cmd,0)
        with patch.object(mod.shutil,'which',lambda name:name if name in ('soffice','pdftoppm') else None),patch.object(mod.subprocess,'run',convert):
            self.assertEqual(mod.cmd_audit(args),0)
            data=json.loads(self.path.read_text())
            self.assertEqual(data['rendering']['png_paths'],['preview/slide-01.png'])
            self.case['output_contract']={'required':['case_id','rendering']}
            (self.i/'case.json').write_text(json.dumps(self.case))
            data['rendering']['png_paths']=['bad.png']
            self.path.write_text(json.dumps(data))
            self.assertEqual(mod.cmd_audit(args),1)
            self.assertEqual(json.loads(self.path.read_text()),data)
    def test_history(self):
        for path in Path('tests').glob('test_round*.py'):
            shutil.copy(path,self.base)
            shutil.copy('tests/build_fixtures.py',self.base)
            r=subprocess.run([sys.executable,str(self.base/path.name),'--tool',str(tool)],capture_output=True,text=True)
            self.assertEqual(r.returncode,0,r.stdout+r.stderr)
            if 'round2' in path.name: self.assertIn('ROUND2_ASSERT_PASS=True',r.stdout)
            else:
                print(r.stdout)
                self.assertIn('rc=0 preview.pdf=True slide-01..03=[True, True, True]',r.stdout)
                self.assertIn('missing declared preview path) rc=1',r.stdout)
if __name__=='__main__': unittest.main(verbosity=2)
