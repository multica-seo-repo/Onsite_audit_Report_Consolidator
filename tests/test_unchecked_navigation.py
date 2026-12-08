import unittest
from pathlib import Path
import sys
import openpyxl

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from workbook import template_navigation


class TemplateSubpages(unittest.TestCase):
    def test_gid_range_blank_and_unknown_section(self):
        book=openpyxl.Workbook()
        main=book.active
        tab=book.create_sheet('8. Mobile checks')
        tab['A3']='Address'
        tab['A4']='Existing target'
        main['G2']='#gid=2468&range=A4'
        targets,gaps=template_navigation(book,main,{'8.1':2,'8.8':3,'99.1':4},{},{'topics':{}})
        self.assertEqual(targets,{'8.1':[tab.title,'A4'],'8.8':[tab.title,'A3']})
        self.assertIn('G4',gaps['99.1'])
