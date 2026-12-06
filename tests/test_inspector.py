import hashlib
import tempfile
import unittest
import warnings
from pathlib import Path
from zipfile import ZipFile

from inspector import CP, CT, DC, MAIN_TYPE, RELS, W, W_STRICT, inspect_docx

OD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def package(word_ns=W):
    return {
        "[Content_Types].xml": f'<Types xmlns="{CT}"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{MAIN_TYPE}"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{RELS}"><Relationship Id="rId1" Type="{OD}/officeDocument" Target="word/document.xml"/></Relationships>',
        "word/document.xml": f'<w:document xmlns:w="{word_ns}"><w:body><w:p/></w:body></w:document>',
    }


class InspectTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name, "перед отправкой.docx")

    def save(self, parts):
        with ZipFile(self.path, "w") as archive:
            for key, value in parts.items():
                archive.writestr(key, value)
        return self.path

    def test_minimal_document_has_no_selected_markers(self):
        self.assertEqual(inspect_docx(self.save(package())), [])

    def test_metadata_comments_headers_embedded_and_unchanged_original(self):
        parts = package()
        parts.update({
            "docProps/core.xml": f'<cp:coreProperties xmlns:cp="{CP}" xmlns:dc="{DC}"><dc:creator>Анна</dc:creator><cp:lastModifiedBy>Иван</cp:lastModifiedBy></cp:coreProperties>',
            "word/comments.xml": f'<w:comments xmlns:w="{W}"><w:comment w:id="0" w:author="Анна"><w:p/></w:comment></w:comments>',
            "word/header1.xml": f'<w:hdr xmlns:w="{W}"><w:p><w:del w:id="1" w:author="Иван"><w:r><w:delText>Старая сумма</w:delText></w:r></w:del></w:p></w:hdr>',
            "word/_rels/document.xml.rels": f'<Relationships xmlns="{RELS}"><Relationship Type="{OD}/package" Target="embeddings/old.xlsx" Id="rId3"/></Relationships>',
        })
        self.save(parts)
        original = hashlib.sha256(self.path.read_bytes()).digest()
        findings = {f.category: f for f in inspect_docx(self.path)}
        self.assertEqual(len(findings), 5)
        self.assertEqual(findings["Автор документа"].detail, "Анна")
        self.assertEqual(findings["Последний редактор"].detail, "Иван")
        self.assertIn("Анна", findings["Комментарии"].detail)
        self.assertEqual(findings["Следы исправлений"].part, "word/header1.xml")
        self.assertIn("old.xlsx", findings["Ссылки на вложенные объекты"].detail)
        self.assertEqual(hashlib.sha256(self.path.read_bytes()).digest(), original)

    def test_strict_and_unusual_part_name(self):
        parts = package(W_STRICT)
        parts["_rels/.rels"] = parts["_rels/.rels"].replace(OD, "http://purl.oclc.org/ooxml/officeDocument/relationships")
        parts["custom/review.content"] = f'<w:comments xmlns:w="{W_STRICT}"><w:comment w:id="7"/></w:comments>'
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("</Types>", '<Override PartName="/custom/review.content" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>')
        self.assertEqual(inspect_docx(self.save(parts))[0].category, "Комментарии")

    def test_tracking_switch_and_unrelated_tags_are_not_revisions(self):
        parts = package()
        parts["word/settings.xml"] = f'<w:settings xmlns:w="{W}"><w:trackRevisions/></w:settings>'
        parts["customXml/item1.xml"] = '<root><comment/><del/></root>'
        self.assertEqual(inspect_docx(self.save(parts)), [])

    def test_comments_aggregate_and_limit_example_names(self):
        parts = package()
        comments = "".join(f'<w:comment w:id="{i}" w:author="Имя {i}"/>' for i in range(9))
        parts["word/comments.xml"] = f'<w:comments xmlns:w="{W}">{comments}</w:comments>'
        findings = inspect_docx(self.save(parts))
        self.assertEqual(len(findings), 1)
        self.assertIn("9.", findings[0].detail)
        self.assertNotIn("Имя 3", findings[0].detail)

    def test_coauthor_conflicts_use_word_author_attributes(self):
        parts = package()
        ns = "http://schemas.microsoft.com/office/word/2010/wordml"
        markup = f'<w:p xmlns:w14="{ns}"><w14:conflictIns w:id="1" w:author="Елена"><w:r><w:t>Правка</w:t></w:r></w14:conflictIns><w14:conflictDel w:id="2" w:author="Пётр"><w:r><w:delText>Черновик</w:delText></w:r></w14:conflictDel></w:p>'
        parts["word/document.xml"] = parts["word/document.xml"].replace("<w:p/>", markup)
        found = inspect_docx(self.save(parts))
        self.assertEqual(len(found), 1)
        self.assertEqual(found[0].category, "Следы исправлений")
        self.assertIn("Елена", found[0].detail)
        self.assertIn("Пётр", found[0].detail)

    def test_comments_override_uses_opc_ascii_case_equivalence(self):
        parts = package()
        parts["custom/Review.part"] = f'<w:comments xmlns:w="{W}"><w:comment w:id="7" w:author="Автор"/></w:comments>'
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("</Types>", '<Override PartName="/CUSTOM/review.PART" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>')
        parts["word/_rels/document.xml.rels"] = f'<Relationships xmlns="{RELS}"><Relationship Id="rId5" Type="{OD}/comments" Target="../custom/Review.part"/></Relationships>'
        self.assertEqual([f.part for f in inspect_docx(self.save(parts))], ["custom/Review.part"])

    def test_main_relocated_and_case_varies_between_zip_target_and_override(self):
        parts = package(W_STRICT)
        parts["Source/Main.xml"] = parts.pop("word/document.xml")
        parts["_rels/.rels"] = parts["_rels/.rels"].replace("word/document.xml", "source/main.xml").replace(OD, "http://purl.oclc.org/ooxml/officeDocument/relationships")
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("/word/document.xml", "/SOURCE/MAIN.XML")
        self.assertEqual(inspect_docx(self.save(parts)), [])

    def test_utf8_percent_encoded_part_names_and_relocated_main(self):
        parts = package()
        parts["word/%D1%86.xml"] = parts.pop("word/document.xml")
        for name in ("_rels/.rels", "[Content_Types].xml"):
            parts[name] = parts[name].replace("word/document.xml", "word/%d1%86.xml")
        parts["custom/%D1%86.data"] = f'<w:comments xmlns:w="{W}"><w:comment w:id="0" w:author="Тест"/></w:comments>'
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("</Types>", '<Override PartName="/custom/ц.data" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>')
        self.assertEqual([f.part for f in inspect_docx(self.save(parts))], ["custom/%D1%86.data"])

    def test_encoded_slash_does_not_alias_a_different_main_part(self):
        parts = package()
        parts["_rels/.rels"] = parts["_rels/.rels"].replace("word/document.xml", "word%2Fdocument.xml")
        with self.assertRaises(ValueError):
            inspect_docx(self.save(parts))

    def test_ambiguous_case_equivalent_parts_are_reported(self):
        parts = package()
        parts["Word/DOCUMENT.XML"] = parts["word/document.xml"]
        with self.assertRaisesRegex(ValueError, "повторяющиеся"):
            inspect_docx(self.save(parts))

    def test_invalid_xml_and_dtd_report_failure(self):
        for broken in ("<bad", '<!DOCTYPE root [<!ENTITY x "private">]><root>&x;</root>'):
            with self.subTest(broken=broken):
                parts = package()
                parts["word/comments.xml"] = broken
                with self.assertRaises(ValueError):
                    inspect_docx(self.save(parts))

    def test_wrong_package_or_bad_main_fails(self):
        for parts in ({}, {**package(), "word/document.xml": "<sheet/>"},
                      {**package(), "_rels/.rels": f'<Relationships xmlns="{RELS}"/>'}):
            with self.subTest(parts=list(parts)):
                with self.assertRaises(ValueError):
                    inspect_docx(self.save(parts))
        self.path.write_bytes(b"not a docx")
        with self.assertRaises(ValueError):
            inspect_docx(self.path)

    def test_duplicate_rejected(self):
        self.save(package())
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            with ZipFile(self.path, "a") as archive:
                archive.writestr("word/document.xml", "<x/>")
        with self.assertRaisesRegex(ValueError, "повторяющиеся"):
            inspect_docx(self.path)


if __name__ == "__main__":
    unittest.main()
