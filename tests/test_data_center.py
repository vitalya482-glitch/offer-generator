"""Data Center pricing, review gates, templates and generated documents."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from docx import Document
from openpyxl import Workbook, load_workbook

from brands.data_center import read_calculation
from core.models import OfferContext
from core.offer_workflow import effective_review, generate_reviewed, read_review
from core.runtime_paths import resource_path
from core.template_bindings import DEFAULT_TEMPLATES, validate_template


def row_calc(path):
    book=Workbook()
    sheet=book.active
    sheet.title='DDP Astana 23-11-25 v(2)'
    sheet.append(['#','Model','Quantity','Price per unit','Total per quantity',
                  'Margin USD','Rate of currency','Financing + reserve','Total per unit','TOTAL'])
    sheet.append([1,'Stulz ceiling unit',3,10,30,20,510,8,100,300])
    sheet.append([2,'Cable',45.9,1,45.9,30,510,8,5,229.5])
    sheet.append([None,None,None,None,None,None,None,None,'TOTAL',529.5])
    for row in (2,3):
        sheet.cell(row,6).number_format='[$$-409]#,##0.00'
        for col in (9,10): sheet.cell(row,col).number_format='#,##0.00 "₸"'
    book.save(path)
    book.close()
    return sheet.title


def text(path):
    doc=Document(path)
    return '\n'.join([p.text for p in doc.paragraphs]+[c.text for t in doc.tables for r in t.rows for c in r.cells])


class DataCenterTest(TestCase):
    def context(self,path,sheet):
        return OfferContext('Data Center',path.parent,resource_path(DEFAULT_TEMPLATES['data_center']),
                            path,path.parent/'wrong-output','Тестовый клиент',sheet_name=sheet)

    def test_vertical_final_prices_currency_fractional_qty_and_unknown_vat(self):
        with TemporaryDirectory() as directory:
            path=Path(directory).resolve()/'Calc.xlsx'
            parsed=read_calculation(path,row_calc(path))
            self.assertEqual(parsed.currency,'KZT')
            self.assertEqual(parsed.exchange_rate,510)
            self.assertIsNone(parsed.vat_percent)
            self.assertIsNone(parsed.vat_included)
            self.assertEqual([(i.qty,i.unit_price,i.total_price) for i in parsed.items],[(3,100,300),(45.9,5,229.5)])

    def test_mismatch_and_mixed_currencies_are_rejected(self):
        with TemporaryDirectory() as directory:
            path=Path(directory).resolve()/'Calc.xlsx'
            title=row_calc(path)
            book=load_workbook(path)
            book.active['J4']=999
            book.save(path)
            book.close()
            with self.assertRaisesRegex(ValueError,'отличается'):
                read_review(path,title,'data_center')
            book=load_workbook(path)
            book.active['J4']=529.5
            book.active['J3'].number_format='#,##0.00 "EUR"'
            book.save(path)
            book.close()
            with self.assertRaisesRegex(ValueError,'разные валюты'):
                read_review(path,title,'data_center')

    def test_horizontal_calc_and_selected_rows_generate_without_specs(self):
        with TemporaryDirectory() as directory:
            path=Path(directory).resolve()/'Calc.xlsx'
            book=Workbook()
            sheet=book.active
            sheet.title='Calc'
            for row in [['Model','Stulz','Riello'],['Quantity',2,1],['Total per unit',100,200],
                        ['VAT, %',12],['TOTAL',200,200],['Rate of currency',1],['DDP Astana']]:
                sheet.append(row)
            # Final EUR prices must win over a helper dollar amount.
            sheet['D5']=500
            sheet['D5'].number_format='[$$-409]#,##0.00'
            for cell in ('B3','C3','B5','C5'):
                sheet[cell].number_format='#,##0.00 "EUR"'
            book.save(path)
            book.close()
            review=read_review(path,'Calc','data_center')
            self.assertEqual(len(review.items),2)
            self.assertEqual(review.currency,'EUR')
            self.assertEqual(review.vat,12)
            output=generate_reviewed(review,{'0'},{'payment_terms':'Оплата по договору','delivery_time':'12 недель'},self.context(path,'Calc'))
            content=text(output)
            self.assertIn('200,00',content)
            self.assertIn('с учетом НДС 12%',content)
            self.assertIn('Оплата по договору',content)
            self.assertIn('12 недель',content)
            self.assertNotIn('{{',content)
            self.assertEqual(len(Document(output).tables),2)
            self.assertEqual(len(Document(output).tables[0].rows),3)
            self.assertNotIn('Технические характеристики',content)

    def test_missing_vat_gates_and_net_prices_preserved(self):
        with TemporaryDirectory() as directory:
            path=Path(directory).resolve()/'Calc.xlsx'
            title=row_calc(path)
            source=path.read_bytes()
            review=read_review(path,title,'data_center')
            context=self.context(path,title)
            with self.assertRaisesRegex(ValueError,'укажите ставку'):
                generate_reviewed(review,{'0'},{'vat_included':True},context)
            with self.assertRaisesRegex(ValueError,'включён ли НДС'):
                generate_reviewed(review,{'0'},{'vat':12},context)
            net_offer = generate_reviewed(review,{'1'},{'vat_included':False},context)
            self.assertIn('без НДС', text(net_offer))
            self.assertIn('229,50', text(net_offer))
            parameters={'vat':12,'vat_included':False,'payment_terms':'70% предоплата'}
            effective=effective_review(review,{'1'},parameters)
            self.assertEqual(effective.items[0].total,229.5)
            template=context.template_path.read_bytes()
            output=generate_reviewed(review,{'1'},parameters,context)
            content=text(output)
            self.assertIn('229,50',content)
            self.assertIn('без учета НДС 12%',content)
            self.assertIn('эксклюзивный дистрибьютор STULZ в Республике Казахстан.',content)
            for brand in ('Riello', 'Baifa', 'Eltek', 'Narada', 'Vision', 'Leoch'):
                self.assertNotIn(brand, content)
            self.assertNotIn('Stulz ceiling unit',content)
            self.assertNotIn('{{',content)
            self.assertEqual(output.parent,path.parent)
            self.assertEqual(path.read_bytes(),source)
            self.assertEqual(context.template_path.read_bytes(),template)
            second=generate_reviewed(review,{'1'},parameters,context)
            self.assertNotEqual(output,second)

    def test_default_template_valid_and_no_spec_tags(self):
        path=resource_path(DEFAULT_TEMPLATES['data_center'])
        self.assertTrue(validate_template('data_center',path).valid)
        self.assertNotIn('technical_specs',text(path))
        self.assertNotIn('opt_name',text(path))
