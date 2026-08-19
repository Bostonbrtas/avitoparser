import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from main import (
    Listing,
    article_matches,
    build_search_url,
    is_moscow_or_oblast,
    parse_listings,
    parse_price,
    process_article,
    process_html,
    select_cheapest,
    write_xlsx,
)


def item(
    *,
    number: int,
    price: str | None,
    condition: str,
    location: str,
    href: str,
    title: str | None = None,
) -> str:
    price_html = (
        f'<p data-marker="item-price"><meta itemprop="price" content="{price}"></p>'
        if price is not None
        else ""
    )
    return f'''<div data-marker="item">
        <a data-marker="item-title" href="{href}">{title or f"Объявление {number}"}</a>
        {price_html}<span data-marker="item-status">{condition}</span>
        <div data-marker="item-location">{location}</div>
    </div>'''


class AvitoMiniParserTests(unittest.TestCase):
    def test_builds_moscow_search_url(self) -> None:
        url = build_search_url("223112R020")
        self.assertIn("/moskva_i_mo/", url)
        self.assertIn("q=223112R020", url)
        self.assertIn("s=1", url)

    def test_rejects_zero_as_an_unspecified_price(self) -> None:
        self.assertIsNone(parse_price("0 ₽"))
        self.assertEqual(parse_price("2 750 ₽"), 2750)

    def test_parses_nested_price_once_when_schema_org_price_is_missing(self) -> None:
        html = '''<div data-marker="item">
            <a data-marker="item-title" href="/moskva/listing_1">223112R020</a>
            <div data-marker="item-price"><span data-marker="item-price-value">3 250 ₽</span></div>
            <span data-marker="item-status">Новое</span>
            <div data-marker="item-location">Москва</div>
        </div>'''

        self.assertEqual(parse_listings(html)[0].price, 3250)

    def test_matches_only_moscow_or_moscow_oblast_locations(self) -> None:
        self.assertTrue(is_moscow_or_oblast("Московская обл., Подольск"))
        self.assertTrue(is_moscow_or_oblast("г. Москва"))
        self.assertTrue(is_moscow_or_oblast("Раменское"))
        self.assertTrue(is_moscow_or_oblast("Пущино"))
        self.assertFalse(is_moscow_or_oblast("Клинцы, Брянская область"))

    def test_matches_article_with_optional_hyphen(self) -> None:
        listing = Listing(
            title="Масляный насос",
            price=100,
            location="Москва",
            condition="Новое",
            url="https://www.avito.ru/moskva/item_1",
            search_text="Масляный насос 23300-2F700",
        )
        self.assertTrue(article_matches(listing, "233002F700"))

    def test_does_not_match_article_as_part_of_a_different_number(self) -> None:
        template = {
            "title": "Деталь",
            "price": 100,
            "location": "Москва",
            "condition": "Новое",
            "url": "https://www.avito.ru/moskva/item_1",
        }
        self.assertFalse(
            article_matches(
                Listing(search_text="X223112R020", **template),
                "223112R020",
            )
        )
        self.assertFalse(
            article_matches(
                Listing(search_text="223112R0200", **template),
                "223112R020",
            )
        )

    def test_filters_deduplicates_sorts_and_limits(self) -> None:
        html = "".join(
            [
                item(number=1, price="500", condition="Новое", location="Москва", href="/one"),
                item(number=2, price="100", condition="Новое", location="Москва", href="/moskva/item_2?x=1"),
                item(number=3, price="200", condition="Новое", location="Подольск", href="/three"),
                item(number=4, price="300", condition="Новое", location="Москва", href="/four"),
                item(number=5, price="400", condition="Новое", location="Москва", href="/five"),
                item(number=6, price="600", condition="Новое", location="Москва", href="/six"),
                item(number=7, price="50", condition="Б/у", location="Москва", href="/used"),
                item(number=8, price="40", condition="Новое", location="Санкт-Петербург", href="/other"),
                item(number=9, price=None, condition="Новое", location="Москва", href="/no-price"),
                item(number=10, price="90", condition="Новое", location="Москва", href="/another-city/item_2?duplicate=yes"),
            ]
        )

        selected = select_cheapest(parse_listings(html))

        self.assertEqual([listing.price for listing in selected], [90, 200, 300, 400, 500])
        self.assertEqual(len(selected), 5)
        self.assertTrue(all(listing.condition == "Новое" for listing in selected))

    def test_creates_not_found_row_for_empty_results_page(self) -> None:
        rows = process_html(
            "223112R020",
            "<html><body>По вашему запросу ничего не найдено</body></html>",
            "fixture",
            "2026-08-18T12:00:00+03:00",
        )

        self.assertEqual(rows[0]["status"], "не найдено")
        self.assertEqual(rows[0]["price"], "")

    def test_excludes_related_listing_without_requested_article(self) -> None:
        html = item(
            number=1,
            price="100",
            condition="Новое",
            location="Москва",
            href="/moskva/related_1",
        )

        rows = process_html(
            "223112R020",
            html,
            "fixture",
            "2026-08-18T12:00:00+03:00",
        )

        self.assertEqual(rows[0]["status"], "не найдено")

    def test_rejects_used_card_when_its_title_mentions_new(self) -> None:
        html = '''<div data-marker="item">
            <a data-marker="item-title" href="/moskva/related_2">Новое поступление 223112R020</a>
            <p data-marker="item-price"><meta itemprop="price" content="100"></p>
            <span>Б/у</span>
            <div data-marker="item-location">Москва</div>
        </div>'''

        rows = process_html(
            "223112R020",
            html,
            "fixture",
            "2026-08-18T12:00:00+03:00",
        )

        self.assertEqual(rows[0]["status"], "не найдено")

    def test_rejects_external_listing_url(self) -> None:
        html = item(
            number=1,
            price="100",
            condition="Новое",
            location="Москва",
            href="https://example.invalid/listing_1",
            title="223112R020",
        )

        rows = process_html(
            "223112R020",
            html,
            "fixture",
            "2026-08-18T12:00:00+03:00",
        )

        self.assertEqual(rows[0]["status"], "не найдено")

    def test_unreadable_fixture_creates_error_row(self) -> None:
        with TemporaryDirectory() as directory:
            fixtures_dir = Path(directory)
            (fixtures_dir / "223112R020.html").write_bytes(b"\xff")
            rows = process_article(
                "223112R020",
                "fixtures",
                fixtures_dir,
                timeout=1,
                checked_at="2026-08-18T12:00:00+03:00",
            )

        self.assertEqual(rows[0]["status"], "ошибка")

    def test_writes_formatted_xlsx(self) -> None:
        rows = [
            {
                "article": "223112R020",
                "search_query": "223112R020",
                "title": "Прокладка ГБЦ 223112R020",
                "price": 2750,
                "location": "Москва",
                "condition": "Новое",
                "url": "https://www.avito.ru/moskva/listing_123",
                "price_rank": 1,
                "checked_at": "2026-08-19T14:00:00+05:00",
                "status": "найдено",
                "error_message": "",
                "source": "live",
            }
        ]
        with TemporaryDirectory() as directory:
            output = Path(directory) / "result.xlsx"
            output.write_text("неполная предыдущая версия", encoding="utf-8")
            write_xlsx(rows, output)
            workbook = load_workbook(output)

        self.assertEqual(workbook.sheetnames, ["Сводка", "Результаты"])
        results = workbook["Результаты"]
        self.assertEqual(results["A1"].value, "Мониторинг объявлений Avito")
        self.assertEqual(results["D7"].value, 2750)
        self.assertEqual(results["D7"].number_format, '#,##0 "₽"')
        self.assertEqual(results.freeze_panes, "A7")
        self.assertIn("AvitoResults", results.tables)
        self.assertIsNone(results.auto_filter.ref)
        self.assertEqual(results["G7"].hyperlink.target, "https://www.avito.ru/moskva/listing_123")


if __name__ == "__main__":
    unittest.main()
