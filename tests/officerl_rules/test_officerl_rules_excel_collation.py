from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

from officerl_rules import rules_common
from officerl_rules.excel_rules.table_pivot import pivot_items_in_order
from officerl_rules.ooxml import OpenXmlPackage

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"

LIBREOFFICE_CHINESE, EXCEL_CHINESE, OTHER_LOCALES = rules_common.TEXT_COLLATIONS


def in_order(collation, texts: list[str]) -> bool:
    keys = [collation(text) for text in texts]
    return keys == sorted(keys)


class TextCollationTests(unittest.TestCase):
    def test_accents_case_and_width_sort_with_the_plain_letter(self) -> None:
        names = ["Adams Bo", "émile Roux", "Eva Strom", "ＫＡＹ", "Zoe Park"]
        for collation in rules_common.TEXT_COLLATIONS:
            self.assertTrue(in_order(collation, names))
            self.assertEqual(collation("Émile"), collation("emile"))
            self.assertEqual(collation("Ølsen"), collation("olsen"))
            self.assertEqual(collation("Straße"), collation("strasse"))

    def test_spaces_and_punctuation_sort_before_digits_and_digits_before_letters(self) -> None:
        for collation in rules_common.TEXT_COLLATIONS:
            self.assertTrue(in_order(collation, ["a b", "a_b", "a-b", "a1", "ab"]))
            # Digits in text compare one by one, as a sort without natural ordering reads them.
            self.assertTrue(in_order(collation, ["10", "2", "A"]))

    def test_chinese_sorts_by_its_pinyin_whatever_its_gb2312_level(self) -> None:
        # 璐 (lu) is a level-2 character: its GB code sits after 张 (zhang).
        names = ["安安", "李四", "璐璐", "张三"]
        for collation in (LIBREOFFICE_CHINESE, EXCEL_CHINESE):
            self.assertTrue(in_order(collation, names))
        self.assertFalse(names == sorted(names, key=lambda text: text.encode("gb18030")))

    def test_libreoffice_puts_chinese_before_latin_and_excel_after(self) -> None:
        self.assertTrue(in_order(LIBREOFFICE_CHINESE, ["1", "张三", "Apple"]))
        self.assertTrue(in_order(EXCEL_CHINESE, ["1", "Apple", "张三"]))
        self.assertTrue(in_order(OTHER_LOCALES, ["1", "Apple", "Ωmega", "张三"]))

    def test_other_locales_sort_chinese_by_radical_and_stroke(self) -> None:
        # 一 (yi) and 丁 (ding): pinyin puts 丁 first, radical and stroke count 一.
        self.assertTrue(in_order(OTHER_LOCALES, ["一", "丁"]))
        self.assertTrue(in_order(LIBREOFFICE_CHINESE, ["丁", "一"]))

    def test_every_listed_character_has_its_own_place(self) -> None:
        for order in rules_common.HAN_ORDER_FILES:
            ranks = rules_common.han_ranks(order)
            self.assertGreater(len(ranks), 27000)
            self.assertEqual(len(set(ranks.values())), len(ranks))


class PivotItemOrderTests(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self._temporary.cleanup)
        self.root = Path(self._temporary.name)

    def pivot(self, cache_items: list[str], listed: list[int]) -> OpenXmlPackage:
        """One pivot table whose row field lists the cache's text items in the order ``listed`` gives."""
        path = self.root / f"pivot{len(list(self.root.iterdir()))}.xlsx"
        shared = "".join(f'<s v="{item}"/>' for item in cache_items)
        items = "".join(f'<item x="{index}"/>' for index in listed)
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "xl/pivotTables/pivotTable1.xml",
                f'<pivotTableDefinition xmlns="{S}"><pivotFields count="1">'
                f'<pivotField axis="axisRow"><items>{items}<item t="default"/></items></pivotField>'
                "</pivotFields></pivotTableDefinition>",
            )
            archive.writestr(
                "xl/pivotTables/_rels/pivotTable1.xml.rels",
                f'<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" '
                f'Type="{R}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>'
                "</Relationships>",
            )
            archive.writestr(
                "xl/pivotCache/pivotCacheDefinition1.xml",
                f'<pivotCacheDefinition xmlns="{S}"><cacheFields count="1"><cacheField name="姓名">'
                f"<sharedItems>{shared}</sharedItems></cacheField></cacheFields></pivotCacheDefinition>",
            )
        return OpenXmlPackage(path)

    def test_items_libreoffice_sorted_in_a_chinese_locale_are_ascending(self) -> None:
        # The order LibreOffice under zh_CN lists the items of a field it sorts A to Z.
        cache = ["张三", "Apple", "璐璐", "安安", "李四"]
        ascending = [3, 4, 2, 0, 1]
        doc = self.pivot(cache, ascending)
        self.assertTrue(pivot_items_in_order(doc, "xl/pivotTables/pivotTable1.xml", 0, False))
        self.assertFalse(pivot_items_in_order(doc, "xl/pivotTables/pivotTable1.xml", 0, True))
        doc = self.pivot(cache, list(reversed(ascending)))
        self.assertTrue(pivot_items_in_order(doc, "xl/pivotTables/pivotTable1.xml", 0, True))
        doc = self.pivot(cache, [3, 4, 0, 2, 1])
        self.assertFalse(pivot_items_in_order(doc, "xl/pivotTables/pivotTable1.xml", 0, False))


if __name__ == "__main__":
    unittest.main()
