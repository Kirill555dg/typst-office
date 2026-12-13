"""ODT export metadata tests independent of the installed office suite."""
from io import BytesIO
from types import SimpleNamespace
import unittest
from zipfile import ZipFile

from lxml import etree

from typst_office.odt import Odt
from typst_office.odt_metadata import MANIFEST, NS, audit_odt, update_odt


def _xml(body):
    declarations = ' '.join(f'xmlns:{k}="{v}"' for k, v in NS.items())
    return body.replace(' ', ' ' + declarations + ' ', 1).encode()


class OdtMetadataTest(unittest.TestCase):
    def setUp(self):
        buf = BytesIO()
        Odt().save(buf)
        with ZipFile(buf) as z:
            self.parts = {n: z.read(n) for n in z.namelist()}
        self.meta = SimpleNamespace(
            title='Сводка & расчёты', author='Тест', description='Значение < 1',
            keywords='серия, измерение', language='ru-RU', generator='typst-office 0.4.0',
            created='2025-03-07T09:10:15Z', modified='2026-03-07T09:10:15Z')

    def test_fixed_layout_adds_missing_parts_once(self):
        changes = update_odt(self.parts, self.meta)
        self.assertEqual(set(changes), {MANIFEST, 'meta.xml', 'styles.xml'})
        self.parts.update(changes)
        self.assertEqual(audit_odt(self.parts, self.meta), [])
        self.assertEqual(update_odt(self.parts, self.meta), {})
        doc = etree.fromstring(changes['meta.xml'])
        for key, text in [('dc:title', self.meta.title), ('meta:initial-creator', 'Тест'),
                          ('dc:language', 'ru-RU'), ('meta:generator', self.meta.generator),
                          ('meta:creation-date', self.meta.created), ('dc:date', self.meta.modified),
                          ('dc:description', self.meta.description), ('dc:subject', self.meta.description),
                          ('meta:keyword', self.meta.keywords)]:
            self.assertEqual(doc.findtext('office:meta/' + key, namespaces=NS), text)
        self.assertIsNone(doc.find('office:meta/dc:creator', NS))
        styles = etree.fromstring(changes['styles.xml'])
        self.assertEqual(etree.QName(styles[0]).localname, 'styles')
        self.assertEqual(styles.xpath('//style:text-properties/@fo:country', namespaces=NS), ['RU'])

    def test_writer_keeps_foreign_spans_and_statistics(self):
        self.parts['styles.xml'] = _xml(
            '<office:document-styles office:version="1.3"><office:styles>'
            '<style:default-style style:family="paragraph">'
            '<style:text-properties fo:language="en" fo:country="US"/>'
            '</style:default-style><style:style style:name="Standard" style:family="paragraph">'
            '<style:text-properties fo:language="en" fo:country="US" fo:font-size="14pt"/>'
            '</style:style></office:styles><office:automatic-styles>'
            '<style:style style:name="T1" style:family="text"><style:text-properties '
            'fo:language="fr" fo:country="FR"/></style:style></office:automatic-styles>'
            '</office:document-styles>')
        self.parts['meta.xml'] = _xml(
            '<office:document-meta office:version="1.3"><office:meta>'
            '<dc:creator>Template editor</dc:creator><meta:initial-creator>Template</meta:initial-creator>'
            '<dc:title>Duplicate</dc:title><dc:title>Duplicate</dc:title>'
            '<meta:editing-duration>PT1M</meta:editing-duration><meta:editing-cycles>2</meta:editing-cycles>'
            '<meta:document-statistic meta:page-count="3"/></office:meta></office:document-meta>')
        self.meta.language = 'ru'
        self.meta.author = ''
        self.parts.update(update_odt(self.parts, self.meta))
        self.assertEqual(audit_odt(self.parts, self.meta), [])
        fields = etree.fromstring(self.parts['meta.xml'])
        for key in ('dc:creator', 'meta:initial-creator', 'meta:editing-duration', 'meta:editing-cycles'):
            self.assertIsNone(fields.find('office:meta/' + key, NS))
        self.assertEqual(fields.xpath('//meta:document-statistic/@meta:page-count', namespaces=NS), ['3'])
        styles = etree.fromstring(self.parts['styles.xml'])
        self.assertEqual(styles.xpath('//style:text-properties/@fo:language', namespaces=NS), ['ru', 'ru', 'fr'])
        self.assertEqual(styles.xpath('//style:text-properties/@fo:country', namespaces=NS), ['FR'])
        self.assertEqual(styles.xpath('//style:text-properties/@fo:font-size', namespaces=NS), ['14pt'])

    def test_script_and_complex_tags(self):
        for tag, attrs in [('sr-Latn-RS', {'language': 'sr', 'script': 'Latn', 'country': 'RS'}),
                           ('en-US-x-example', {'rfc-language-tag': 'en-US-x-example'})]:
            with self.subTest(tag=tag):
                self.meta.language = tag
                self.parts.update(update_odt(self.parts, self.meta))
                self.assertEqual(audit_odt(self.parts, self.meta), [])
                props = etree.fromstring(self.parts['styles.xml']).find('.//style:text-properties', NS)
                self.assertEqual({etree.QName(k).localname: v for k, v in props.items()}, attrs)

    def test_no_language_or_dates(self):
        self.parts['meta.xml'] = _xml(
            '<office:document-meta office:version="1.3"><office:meta>'
            '<dc:description>Template</dc:description><dc:subject>Template</dc:subject>'
            '</office:meta></office:document-meta>')
        self.meta.language = self.meta.created = self.meta.modified = self.meta.description = ''
        self.parts.update(update_odt(self.parts, self.meta))
        self.assertEqual(audit_odt(self.parts, self.meta), [])
        fields = etree.fromstring(self.parts['meta.xml'])
        for key in ('dc:language', 'meta:creation-date', 'dc:date', 'dc:description', 'dc:subject'):
            self.assertIsNone(fields.find('office:meta/' + key, NS))

    def test_detects_mismatch_and_missing_parts_without_values(self):
        self.assertTrue(audit_odt(self.parts, self.meta))
        self.parts.update(update_odt(self.parts, self.meta))
        self.parts['styles.xml'] = self.parts['styles.xml'].replace(b'"ru"', b'"de"')
        self.meta.title = 'private'
        problems = ' '.join(audit_odt(self.parts, self.meta))
        self.assertIn('dc:title', problems)
        self.assertIn('стиля', problems)
        self.assertNotIn('private', problems)
        self.assertNotIn('Сводка', problems)
        self.parts[MANIFEST] = b'<!DOCTYPE test><test/>'
        self.assertTrue(audit_odt(self.parts, self.meta))
