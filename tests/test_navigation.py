"""Navigation regressions using synthetic evidence only."""
import json
import unittest
from unittest.mock import patch

import openpyxl
from openpyxl.worksheet.hyperlink import Hyperlink

import test_consolidator as fixtures
import workbook


class NavigationTests(unittest.TestCase):
    def setUp(self):
        self.case=fixtures.ConsolidationTests()
        self.case.setUp()
        self.addCleanup(self.case.doCleanups)

    def test_missing_report_clears_stale_links_and_preserves_gsc(self):
        self.case.report()
        w=openpyxl.load_workbook(self.case.template)
        main=w['SEO Implementation Checklist']
        main['G2']='GSC link'
        main['G2'].hyperlink=Hyperlink(ref='G2',location='gid=123')
        main['G3']='=HYPERLINK("[old.xlsx]Sheet1!A1","Old")'
        main['G3'].hyperlink='file:///old.xlsx'
        main['G4'].hyperlink=Hyperlink(ref='G4',location='heading=obsolete')
        w.save(self.case.template);w.close()
        out=self.case.build()
        w=openpyxl.load_workbook(out);main=w[fixtures.OUTPUT_MAIN]
        for coord in ('G3','G4'):
            self.assertEqual(main[coord].value,'9. Implement HTTPS Protocol')
            self.assertEqual(main[coord].hyperlink.location,"'9. Implement HTTPS Protocol'!A3")
        self.assertEqual(main['G2'].hyperlink.location,'gid=123')
        w.close()
        report=json.loads(out.with_suffix('.validation.json').read_text())
        self.assertIn('7.1',report['navigation_exclusions']['gsc_checks'])
        self.assertTrue(report['navigation_results'])
        workbook.verify(out)

    def test_omitted_link_writer_fails_before_publication(self):
        self.case.report()
        def omit(c,sheet,cell):c.hyperlink=None
        with patch('workbook.navigation',side_effect=omit):
            with self.assertRaisesRegex(ValueError,'navigation target mismatch'):
                self.case.build()
        self.assertFalse(list(self.case.folder.glob('Autocheck*.xlsx')))

    def test_wrong_existing_nonempty_target_stops(self):
        self.case.report()
        original=workbook.navigation
        def wrong(c,sheet,cell):original(c,sheet,'C4' if c.coordinate=='G6' else cell)
        with patch('workbook.navigation',side_effect=wrong):
            with self.assertRaisesRegex(ValueError,'navigation target mismatch'):
                self.case.build()
        self.assertFalse(list(self.case.folder.glob('Autocheck*.xlsx')))

    def test_google_external_missing_and_formula_targets_rejected(self):
        w=openpyxl.Workbook();s=w.active;s['A1']='link';s['B1']='expected'
        links=[[s.title,'A1',s.title,'B1']]
        for target,location in [('file:///old.xlsx',"'Sheet'!B1"),(None,'gid=42'),
                                (None,"'Missing'!B1"),(None,"'Sheet'!B2")]:
            with self.subTest(target=target,location=location):
                s['A1'].hyperlink=Hyperlink(ref='A1',target=target,location=location)
                with self.assertRaises(ValueError):workbook.validate_navigation(w,links)
        workbook.navigation(s['A1'],s.title,'B1')
        s['A1']='=HYPERLINK("https://old.example","Old")'
        with self.assertRaises(ValueError):workbook.validate_navigation(w,links)
        w.close()

    def test_quoted_names_round_trip_after_main_rename(self):
        self.case.report()
        profile=json.loads((fixtures.ROOT/'scripts/profiles.json').read_text())
        profile['output_main_sheet']="Client's SEO Checklist"
        new="11. Client's Sitemap"
        for ident in profile['topics']['sitemap_audit']['targets']:
            profile['topics']['sitemap_audit']['targets'][ident]=new
        p=self.case.folder/'profile.json';p.write_text(json.dumps(profile))
        self.case.manifest['profile']=str(p)
        w=openpyxl.load_workbook(self.case.template);w['11. Sitemap'].title=new
        w.save(self.case.template);w.close()
        out=self.case.build();w=openpyxl.load_workbook(out)
        self.assertEqual(w[profile['output_main_sheet']]['G6'].hyperlink.location,"'11. Client''s Sitemap'!A3")
        self.assertEqual(w[new]['A1'].hyperlink.location,"'Client''s SEO Checklist'!B6")
        w.close();workbook.verify(out)

    def test_sidecar_cannot_omit_expected_navigation(self):
        self.case.report();out=self.case.build()
        side=out.with_suffix('.validation.json');report=json.loads(side.read_text())
        report['navigation_links'].pop()
        side.write_text(json.dumps(report))
        with self.assertRaisesRegex(ValueError,'coverage mismatch'):workbook.verify(out)

    def test_shared_detail_sheet_routes_each_check_to_its_first_record(self):
        self.case.report(statuses={'11.1':'X','11.2':'X'})
        source=self.case.folder/self.case.manifest['sources'][0]['file']
        w=openpyxl.load_workbook(source);s=w['11. Sitemap']
        s.append(['11.2 issue','https://www.example.com/b','Fix b'])
        s.append(['11.1 issue','https://www.example.com/a','Fix a'])
        w.save(source);w.close()
        out=self.case.build();w=openpyxl.load_workbook(out)
        for row,ident in [(6,'11.1'),(7,'11.2')]:
            sheet,cell=workbook.internal_target(w[fixtures.OUTPUT_MAIN].cell(row,7).hyperlink.location)
            self.assertTrue(w[sheet][cell].value.startswith(ident))
        w.close();workbook.verify(out)

    def test_out_of_scope_broken_link_is_preserved_and_reported(self):
        self.case.report()
        w=openpyxl.load_workbook(self.case.template)
        w['9. Implement HTTPS Protocol']['A1'].hyperlink=Hyperlink(ref='A1',location="'Missing legacy sheet'!A1")
        w.save(self.case.template);w.close()
        out=self.case.build();report=json.loads(out.with_suffix('.validation.json').read_text())
        self.assertTrue(any('Missing legacy sheet' in s for s in report['template_warnings']))
        workbook.verify(out)
