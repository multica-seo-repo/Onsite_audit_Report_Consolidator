import json
from pathlib import Path
import sys
import tempfile
import unittest
import openpyxl

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
from image_evidence import SCHEMA, MARKER, package_check, settings, digest
from inputs import read_run
from workbook import build, verify

class CompactImageTests(unittest.TestCase):
    def setUp(self):
        (ROOT/'.runs').mkdir(exist_ok=True)
        self.tmp=tempfile.TemporaryDirectory(dir=ROOT/'.runs');self.addCleanup(self.tmp.cleanup);self.folder=Path(self.tmp.name)
        self.source=self.folder/'20.1-20.2_Example_images_audit_2026-11-19.xlsx'
        self.ep=self.source.with_suffix('.evidence.json')
        opts=settings({'row_limit':5,'preview_rows':3,'target_bytes':8000})
        rows=[['https://example.com/a'+str(i%3),'https://cdn.example.com/b'+str(i%2),''] for i in range(120)]
        c={'id':'20.1','headers':['Source','Destination','Screenshots (If have)'],'rows':rows}
        rec=package_check(c,self.folder,self.source.stem,opts,[])
        rec.update(preview=rows[:3],displayed_rows=3,reason='row_limit',original_finding='120 issue rows recorded.')
        finding='120 issue rows recorded. '+MARKER+' Manifest: '+self.ep.name+'; preview only.'
        rec['checklist']=['20.1','Missing alt','X',finding,'Review decorative images']
        w=openpyxl.Workbook();s=w.active;s.title='Checklist';s.append(['Item No.','Item Name','Initial Check','Findings','Instruction'])
        s.append(rec['checklist']);s.append(['20.2','Oversize','√','No issue rows.','None'])
        d=w.create_sheet('20.1 Image - Alt Text Missing');d.append(['Source','Destination','Example Screenshots (If Applicable)'])
        for row in rows[:3]:d.append(row)
        w.save(self.source);w.close()
        self.em={'schema':SCHEMA,'run_id':'images-run','site_name':'Example','site_url':'https://example.com','audit_date':'2026-11-19','settings':opts,'sources':{},'checks':{'20.1':rec},'workbook':{'file':self.source.name,'sha256':digest(self.source)}}
        self.ep.write_text(json.dumps(self.em))
        w=openpyxl.Workbook();s=w.active;s.title='SEO Implementation Checklist';s.append(['','#','ITEM','Initial Check','Findings','Instruction','Links'])
        for ident in ['7.1','20.1','20.2']:s.append(['',ident,ident+' question'])
        s['D2']='GSC unchanged'
        for ident,title,headers in [('20.1','20.1 Image - Alt Text Missing',['Source','Destination','Example Screenshots (If Applicable)']),('20.2','20.2 Image - Oversize',['Source','Destination','Size (Bytes)'])]:
            d=w.create_sheet(title);d['A1']='Checklist';d.append(['Original notes']);d.append(headers)
        w.save(self.folder/'template.xlsx');w.close()
        self.m={'run_id':'images-run','run_folder':'.','company':'Example','site_hosts':['example.com'],'asset_hosts':['cdn.example.com'],'output_date':'2026-11-19','template':'template.xlsx','sources':[{'file':self.source.name,'date':'2026-11-19','topic':'images_audit','image_evidence':self.ep.name}]}
        self.mp=self.folder/'run.json';self.save()
    def save(self):self.mp.write_text(json.dumps(self.m));self.ep.write_text(json.dumps(self.em));return self.mp
    def test_build_verify_counts_and_internal_navigation(self):
        r=read_run(self.mp);self.assertEqual(r['checks']['20.1']['detail_count'],120);self.assertEqual(len(r['checks']['20.1']['details']),3)
        out=build(self.mp);self.assertEqual(verify(out)['checks'],2)
        report=json.loads(out.with_suffix('.validation.json').read_text());self.assertEqual(report['checks']['20.1']['recorded_detail_rows'],120)
        self.assertIn(self.ep.name,report['delivery_files'])
        w=openpyxl.load_workbook(out);s=w['(auto) SEO Checklist'];self.assertEqual(s['D3'].value,'✖');self.assertEqual(s['D2'].value,'GSC unchanged');self.assertIn('120 reference rows',s['E3'].value);self.assertIsNone(s['G3'].hyperlink.target);w.close()
        (self.folder/self.em['checks']['20.1']['parts'][0]['file']).unlink()
        with self.assertRaises(FileNotFoundError):verify(out)
    def test_missing_manifest_not_accepted_as_full_evidence(self):
        del self.m['sources'][0]['image_evidence'];self.save()
        with self.assertRaisesRegex(ValueError,'explicitly selected'):read_run(self.mp)
    def test_identity_mismatch(self):
        for field in ('run_id','site_name','audit_date'):
            old=self.em[field];self.em[field]='wrong';self.save()
            with self.assertRaises(ValueError):read_run(self.mp)
            self.em[field]=old
    def test_preview_and_counts_tampering(self):
        self.em['checks']['20.1']['reference_rows']=119;self.save()
        with self.assertRaises(ValueError):read_run(self.mp)
    def test_package_checksum_and_gap_rejected(self):
        self.em['checks']['20.1']['parts'][0]['first_row']=2;self.save()
        with self.assertRaises(ValueError):read_run(self.mp)
    def test_legacy_no_manifest_compatible(self):
        w=openpyxl.load_workbook(self.source);w['Checklist']['D2']='3 issue rows recorded.';w.save(self.source);w.close()
        del self.m['sources'][0]['image_evidence'];self.save()
        self.assertEqual(read_run(self.mp)['checks']['20.1']['detail_count'],3)

if __name__=='__main__':unittest.main()
