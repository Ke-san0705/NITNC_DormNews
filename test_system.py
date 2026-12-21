import csv
import base64
import json
import tempfile
import unittest
from pathlib import Path

from report_engine import FORM_DEPARTMENTS, PAPER_ORDER, InputProblem, load_and_merge, merge_rows
from generate import ROOT, compile_once, validate_edition

H = ['Id','開始時刻','完了時刻','メールアドレス','名前','部署','①活動報告','②寮生に対しての連絡事項','③その他']


class NewspaperTests(unittest.TestCase):
    def test_department_list(self):
        self.assertEqual(len(FORM_DEPARTMENTS), 16)
        self.assertEqual(FORM_DEPARTMENTS[0], '三役')
        self.assertEqual(FORM_DEPARTMENTS[-1], '庶務長')
        self.assertEqual(len(PAPER_ORDER), 15)
        self.assertIn('秀峰寮東', PAPER_ORDER)
        self.assertIn('秀峰寮西', PAPER_ORDER)
        self.assertNotIn('秀峰寮', FORM_DEPARTMENTS)

    def test_new_formal_names_and_legacy_aliases(self):
        self.assertIn('秀峰寮東', FORM_DEPARTMENTS)
        self.assertIn('秀峰寮西', FORM_DEPARTMENTS)
        self.assertNotIn('秀峰東寮', FORM_DEPARTMENTS)
        self.assertNotIn('秀峰西寮', FORM_DEPARTMENTS)
        data=[H,
            ['1','','2026/10/29 10:00','','','秀峰東寮','旧形式東①','旧形式東②',''],
            ['2','','2026/10/29 10:01','','','秀峰西寮','旧形式西①','旧形式西②',''],
            ['3','','2026/10/29 10:10','','','秀峰寮東','正式東①','正式東②','']]
        merged=merge_rows(data, 5)
        self.assertEqual(merged.latest['秀峰寮東']['activity'], '正式東①')
        self.assertEqual(merged.latest['秀峰寮西']['activity'], '旧形式西①')
        self.assertEqual(merged.audit['submitted'], 2)

    def test_latest_override_entire_packet(self):
        data=[H,
            ['1','','2026/10/29 10:00','','','翔峰寮','旧①','旧②','旧③'],
            ['2','','2026/10/29 11:00','','','翔峰寮','新①','新②','']]
        merged=merge_rows(data,5)
        self.assertEqual(merged.latest['翔峰寮']['activity'],'新①')
        self.assertNotIn('旧③',merged.latest['翔峰寮']['display'])
        self.assertEqual(merged.audit['duplicates'][0]['count'],2)

    def test_submit_time_over_row_order(self):
        data=[H,['3','','2026/10/29 11:00','','','三役','新','報告',''],
             ['1','','2026/10/28 11:00','','','三役','旧','旧報告','']]
        self.assertEqual(merge_rows(data,5).latest['三役']['activity'],'新')

    def test_sample_files_equal(self):
        root=ROOT/'samples'
        a=load_and_merge(root/'demo_answer.csv',5)
        b=load_and_merge(root/'demo_answer.xlsx',5)
        self.assertEqual(a.latest['翔峰寮']['display'], b.latest['翔峰寮']['display'])
        self.assertEqual(a.latest['秀峰寮東']['display'], b.latest['秀峰寮東']['display'])
        self.assertEqual(a.latest['秀峰寮西']['display'], b.latest['秀峰寮西']['display'])

    def test_shuhou_east_west_independent(self):
        data=[H,
            ['1','','2026/10/29 10:00','','','秀峰寮東','東①旧','東②旧','東③旧'],
            ['2','','2026/10/29 10:02','','','秀峰寮西','西①','西②','西③'],
            ['3','','2026/10/29 10:10','','','秀峰寮東','東①新','東②新','']]
        result=merge_rows(data,5)
        self.assertEqual(result.latest['秀峰寮東']['activity'],'東①新')
        self.assertNotIn('東③旧',result.latest['秀峰寮東']['display'])
        self.assertEqual(result.latest['秀峰寮西']['activity'],'西①')
        self.assertEqual(result.audit['submitted'],2)

    def test_old_ambiguous_shuhou_rejected(self):
        data=[H,['1','','2026/10/29 10:00','','','秀峰寮','作業','連絡','']]
        with self.assertRaisesRegex(InputProblem,'東西を区別'):
            merge_rows(data,5)

    def test_corrupt_csv_rejected(self):
        source=Path('/nonexistent/corrupt_forms.csv')
        if source.exists():
            with self.assertRaises(InputProblem):load_and_merge(source,5)

    def test_uknown_department_rejected(self):
        data=[H,['2','','2026/10/29 11:00','','','架空部署','a','b','']]
        with self.assertRaises(InputProblem):merge_rows(data,5)

    def test_both_pdfs_created_one_page(self):
        with tempfile.TemporaryDirectory() as tmp:
            out=Path(tmp)/'issue'
            r=compile_once(ROOT/'samples'/'demo_answer.xlsx',ROOT/'edition.json',out,5,['typeC','typeB'],False,95)
            self.assertEqual(r['submitted'],5)
            for layout in ('typeC','typeB'):
                pdfs=list((out/layout).glob('*.pdf'))
                self.assertEqual(len(pdfs),1)
                self.assertEqual(pdfs[0].name,f'DormNewsVol5_{layout}.pdf')
                self.assertGreater(pdfs[0].stat().st_size,8000)
            self.assertTrue((out/'status.html').exists())
            for layout in ('typeC','typeB'):
                html_file=next((out/layout).glob('*.html'))
                html=html_file.read_text(encoding='utf-8')
                self.assertIn('data-department=\"秀峰寮東\"', html)
                self.assertIn('data-department=\"秀峰寮西\"', html)
                self.assertNotIn('data-department=\"予備\"', html)
                self.assertIn('秀峰寮東', html)
                self.assertIn('秀峰寮西', html)
                self.assertNotIn('寮生会庶務/vol.', html)
                self.assertIn('発行：2026年10月', html)
                self.assertIn('data-article="3"',html)
            status=(out/'status.html').read_text(encoding='utf-8')
            self.assertIn('5/16部署', status)

    def test_issue_date_updates_and_no_footer(self):
        with tempfile.TemporaryDirectory() as td:
            temp = Path(td)
            edition = json.loads((ROOT/'edition.json').read_text(encoding='utf-8'))
            edition.update(volume=6, issue_year=2027, issue_month=2)
            edition['article1']['image'] = ''  # 写真の参照は本テストでは不要
            target = temp/'edition.json'
            target.write_text(json.dumps(edition, ensure_ascii=False), encoding='utf-8')
            output = temp/'Vol6'
            compile_once(ROOT/'samples'/'demo_answer.xlsx', target, output, 6, ['typeC','typeB'], False, 95)
            for mode in ('typeC','typeB'):
                html = next((output/mode).glob('*.html')).read_text(encoding='utf-8')
                self.assertNotIn('寮生会庶務/vol.', html)
                self.assertIn('発行：2027年2月', html)
            edition['issue_month'] = 13
            target.write_text(json.dumps(edition, ensure_ascii=False), encoding='utf-8')
            with self.assertRaisesRegex(InputProblem, 'issue_month'):
                validate_edition(target, 6)

    def test_image_counts_and_legacy_single(self):
        # Test data includes two synthetic PNG files created within the edition directory.
        pixel=base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/S7sAAAAASUVORK5CYII=")
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            (root/'assets').mkdir()
            for n in (1,2):
                (root/'assets'/f'photo{n}.png').write_bytes(pixel)
            edition=json.loads((ROOT/'edition.json').read_text('utf-8'))
            def read():
                file=root/'edition.json'
                file.write_text(json.dumps(edition,ensure_ascii=False), encoding='utf-8')
                return validate_edition(file,5)[1]
            self.assertEqual(len(read()[0]['image_sources']),0)
            edition['article1']['images']=['assets/photo1.png']
            self.assertEqual(len(read()[0]['image_sources']),1)
            edition['article1']['images']=['assets/photo1.png','assets/photo2.png']
            self.assertEqual(len(read()[0]['image_sources']),2)
            edition['article1']['images']=[]
            edition['article1']['image']='assets/photo1.png'
            edition['article1'].pop('images')
            self.assertEqual(len(read()[0]['image_sources']),1)
            edition['article1']['images']=['assets/photo1.png']
            with self.assertRaisesRegex(InputProblem, '同時に設定'):
                read()
            edition['article1'].pop('image')
            edition['article1']['images']=['assets/photo1.png','assets/photo2.png','assets/photo1.png']
            with self.assertRaisesRegex(InputProblem, '0〜2個'):
                read()
            edition['article1']['images']=['assets/missing.png']
            with self.assertRaisesRegex(InputProblem, '見つかりません'):
                read()

    def test_two_photos_render_in_both_designs(self):
        pixel=base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/S7sAAAAASUVORK5CYII=")
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            (root/'assets').mkdir()
            for n in (1,2):
                (root/'assets'/f'photo{n}.png').write_bytes(pixel)
            edition=json.loads((ROOT/'edition.json').read_text('utf-8'))
            edition['article1']['images']=['assets/photo1.png','assets/photo2.png']
            edition['article2']['images']=['assets/photo1.png']
            file=root/'edition.json'
            file.write_text(json.dumps(edition,ensure_ascii=False),encoding='utf-8')
            out=root/'out'
            compile_once(ROOT/'samples'/'demo_answer.xlsx',file,out,5,['typeC','typeB'],False,95)
            for design in ('typeC','typeB'):
                html=next((out/design).glob('*.html')).read_text('utf-8')
                self.assertIn('data-image-count="2"',html)
                self.assertIn('data-image-count="1"',html)
                self.assertEqual(html.count('alt="記事写真'),3)
                self.assertIn('data-article="3"',html)
                self.assertEqual(len(list((out/design).glob('*.pdf'))),1)

    def test_normal_length_for_all_departments_both_designs(self):
        # 設問①②③が各30文字、合計90文字でも16部署すべて印刷できる。
        a, b, c = '漢' * 30, '連' * 30, '他' * 30
        with tempfile.TemporaryDirectory() as td:
            d=Path(td); src=d/'all30.csv'
            with src.open('w', encoding='utf-8-sig', newline='') as f:
                w=csv.writer(f); w.writerow(H)
                for i, dept in enumerate(FORM_DEPARTMENTS):
                    w.writerow([i+1,'','2026/10/29 10:30','','',dept,a,b,c])
            out=d/'out'
            result=compile_once(src, ROOT/'edition.json', out,5,['typeC','typeB'],False,105)
            self.assertEqual(result['submitted'],16)
            for design in ('typeC','typeB'):
                pdf=next((out/design).glob('*.pdf'))
                self.assertGreater(pdf.stat().st_size, 8000)

    def test_notices_removed_and_intro_same_geometry(self):
        # 旧号のnoticesキーがあっても無視し、両デザインで表示しない。
        with tempfile.TemporaryDirectory() as td:
            d=Path(td); edition=json.loads((ROOT/'edition.json').read_text('utf-8'))
            edition['notices']=['このお知らせは表示されない']
            file=d/'edition.json';file.write_text(json.dumps(edition,ensure_ascii=False),encoding='utf-8')
            out=d/'out'
            compile_once(ROOT/'samples'/'demo_answer.xlsx',file,out,5,['typeC','typeB'],False,105)
            for mode in ('typeC','typeB'):
                html=next((out/mode).glob('*.html')).read_text(encoding='utf-8')
                self.assertNotIn('このお知らせは表示されない',html)
                self.assertNotIn('class="notice"',html)
            css=(ROOT/'templates'/'newspaper.html').read_text(encoding='utf-8')
            self.assertIn('.classic .intro{top:160px;left:35px;width:720px;height:31px;',css)
            self.assertIn('.blue .intro{left:35px;top:160px;width:720px;height:31px;',css)

    def test_restored_report_geometry_and_filled_blue_title(self):
        from playwright.sync_api import sync_playwright
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / 'out'
            compile_once(ROOT/'samples'/'demo_answer.xlsx', ROOT/'edition.json', out, 5, ['typeC','typeB'], False, 95)
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True, executable_path='/usr/bin/chromium' if Path('/usr/bin/chromium').exists() else None)
                for design in ('typeB', 'typeC'):
                    page = browser.new_page(viewport={'width':794,'height':1123})
                    html = next((out/design).glob('*.html')).read_text(encoding='utf-8')
                    page.set_content(html, wait_until='load')
                    metrics = page.evaluate('''() => {
                      const q = selector => document.querySelector(selector).getBoundingClientRect();
                      const text=document.querySelector('.mast-title');
                      return {height:q('.report-grid').height,
                              bottom:q('.report-grid').bottom-q('.paper').top,
                              blueFill:getComputedStyle(text).color,
                              stroke:getComputedStyle(text).webkitTextStrokeWidth,
                              footer:document.querySelector('.footer') !== null};
                    }''')
                    self.assertEqual(metrics['height'],509)
                    self.assertLessEqual(metrics['bottom'],1110)
                    if design == 'typeB':
                        self.assertEqual(metrics['blueFill'],'rgb(20, 105, 182)')
                        self.assertEqual(metrics['stroke'],'0px')
                    self.assertFalse(metrics['footer'])
                    page.close()
                browser.close()

    def test_too_long_body_blocks_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            d=Path(tmp)
            src=d/'too_long.csv'
            with src.open('w',encoding='utf-8-sig',newline='') as f:
                w=csv.writer(f);w.writerow(H)
                w.writerow(['1','','2026/10/29 10:00','','','翔峰寮','長'*140,'連絡'*100,''])
            out=d/'out'
            with self.assertRaises(InputProblem):
                compile_once(src,ROOT/'edition.json',out,5,['typeC'],False,95)
            self.assertFalse(list((out/'typeC').glob('*.pdf')))
            state=json.loads((out/'status.json').read_text(encoding='utf-8'))
            self.assertIn('OVERFLOW',state['status'])


if __name__ == '__main__':unittest.main(verbosity=2)
