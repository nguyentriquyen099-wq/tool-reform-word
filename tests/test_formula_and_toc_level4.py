import unittest
import docx
from core.classifier import WaterfallClassifier, MATH_FORMULA_PATTERN, LIST_BULLET_PATTERN, ParagraphType
from core.numbering_parser import NumberingParser
from core.hsm import HierarchicalStateMachine
from core.toc_manager import TOCManager
from core.pipeline import DocumentStandardizer
from docx.oxml.ns import qn

class TestFormulaAndTOCLevel4(unittest.TestCase):
    def setUp(self):
        self.doc = docx.Document()
        self.num_parser = NumberingParser(self.doc)
        self.classifier = WaterfallClassifier(self.doc, self.num_parser)

    def test_math_formula_pattern(self):
        f1 = "2.5 + 6 × 0.6 + 0.7 + 1.6 + 3.5 = 11.9 m"
        f2 = "3.000.000 + 7.500.000 + 8.500.000 + 372.339.000 = 391.339.000 VNĐ"
        f3 = "10.23 × 6 + 0.9 × 5 = 76.98 m"
        h1 = "1.2.7. Tính toán dự trù chi phí lắp đặt"
        h2 = "1.2.6.4. Sơ đồ kết nối các phòng"
        
        self.assertTrue(bool(MATH_FORMULA_PATTERN.search(f1)))
        self.assertTrue(bool(MATH_FORMULA_PATTERN.search(f2)))
        self.assertTrue(bool(MATH_FORMULA_PATTERN.search(f3)))
        self.assertFalse(bool(MATH_FORMULA_PATTERN.search(h1)))
        self.assertFalse(bool(MATH_FORMULA_PATTERN.search(h2)))

    def test_formula_not_evaluated_as_heading(self):
        # Thiết lập current_path đang ở [1, 2, 7]
        self.classifier.hsm.current_path = [1, 2, 7]
        
        p_formula1 = self.doc.add_paragraph("2.5 + 6 × 0.6 + 0.7 + 1.6 + 3.5 = 11.9 m")
        is_h, h_type, lvl = self.classifier.evaluate_tier3_heading(p_formula1)
        self.assertFalse(is_h)

        p_formula2 = self.doc.add_paragraph("3.000.000 + 7.500.000 + 8.500.000 + 372.339.000 = 391.339.000 VNĐ")
        is_h, h_type, lvl = self.classifier.evaluate_tier3_heading(p_formula2)
        self.assertFalse(is_h)

    def test_list_items_not_ambiguous_candidate(self):
        p_list = self.doc.add_paragraph("a) Tính số mét dây mạng và nẹp mạng cần thiết")
        run = p_list.runs[0]
        run.bold = True
        
        is_ambiguous = self.classifier.is_ambiguous_candidate(p_list)
        is_list, _ = self.classifier.is_tier4_list(p_list)
        
        self.assertFalse(is_ambiguous)
        self.assertTrue(is_list)

    def test_heading_level_4_recognized(self):
        self.classifier.hsm.current_path = [1, 2, 6]
        p_h4 = self.doc.add_paragraph("1.2.6.4. Sơ đồ kết nối các phòng")
        p_h4.runs[0].bold = True
        
        is_h, h_type, lvl = self.classifier.evaluate_tier3_heading(p_h4)
        self.assertTrue(is_h)
        self.assertEqual(lvl, 4)
        self.assertEqual(h_type, ParagraphType.HEADING_4)

    def test_toc_field_switch_level_4(self):
        p_toc = self.doc.add_paragraph()
        TOCManager.create_toc_field(p_toc, use_complex_field=False)
        fld = p_toc._element.find(qn('w:fldSimple'))
        self.assertIsNotNone(fld)
        instr = fld.get(qn('w:instr'))
        self.assertIn(r'\o "1-4"', instr)

    def test_upgrade_toc_field_level(self):
        p_toc = self.doc.add_paragraph()
        TOCManager.create_toc_field(p_toc, use_complex_field=False)
        # Giả lập field cũ 1-3
        fld = p_toc._element.find(qn('w:fldSimple'))
        fld.set(qn('w:instr'), r'TOC \o "1-3" \h \z \u')
        
        TOCManager.upgrade_toc_field_level(self.doc, max_level=4)
        self.assertIn(r'\o "1-4"', fld.get(qn('w:instr')))

if __name__ == '__main__':
    unittest.main()
