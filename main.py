from __future__ import annotations

import argparse
import csv
import os
import re
import sys
import tempfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from html import unescape
from html.parser import HTMLParser
from pathlib import Path
from typing import Iterable
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urljoin, urlsplit, urlunsplit
from urllib.request import Request, urlopen

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


BASE_URL = "https://www.avito.ru"
AVITO_HOSTS = {"avito.ru", "www.avito.ru"}
REGION_SLUG = "moskva_i_mo"
CATEGORY_SLUG = "zapchasti_i_aksessuary"
REQUIRED_CONDITION = "Новое"
MAX_RESULTS_PER_ARTICLE = 5

SORT_BY_PRICE_ASCENDING = "1"
ARTICLES = {
    "223112R020": "Прокладка головки блока цилиндра",
    "233002F700": "Балансирный вал в сборе",
}

# Города Московской области нужны для дополнительной локальной проверки
# location. Это не позволяет случайно включить карточку из другого региона,
# даже если она оказалась на странице московской выдачи.
MOSCOW_OBLAST_CITIES = {
    "апрелевка",
    "балашиха",
    "белоозерский",
    "бронницы",
    "верея",
    "видное",
    "власиха",
    "волоколамск",
    "воскресенск",
    "высоковск",
    "голицыно",
    "дедовск",
    "дзержинский",
    "дмитров",
    "долгопрудный",
    "домодедово",
    "дрезна",
    "дубна",
    "егорьевск",
    "железнодорожный",
    "жуковский",
    "зарайск",
    "звенигород",
    "ивантеевка",
    "истра",
    "кашир",
    "климовск",
    "клин",
    "коломна",
    "королев",
    "котельники",
    "красноармейск",
    "красногорск",
    "краснозаводск",
    "краснознаменск",
    "кубинка",
    "куровское",
    "ликино-дулево",
    "лобня",
    "лосино-петровский",
    "луховицы",
    "лыткарино",
    "люберцы",
    "можайск",
    "мытищи",
    "наро-фоминск",
    "ногинск",
    "одинцово",
    "озеры",
    "орехово-зуево",
    "павловский посад",
    "пересвет",
    "подольск",
    "протвино",
    "пущино",
    "пушкино",
    "раменское",
    "реутов",
    "рошаль",
    "руза",
    "сергиев посад",
    "серпухов",
    "солнечногорск",
    "старая купавна",
    "ступино",
    "талдом",
    "фрязино",
    "химки",
    "хотьково",
    "черноголовка",
    "чехов",
    "шатура",
    "щелково",
    "электрогорск",
    "электросталь",
    "электроугли",
    "яхрома",
    # Крупные посёлки и рабочие посёлки, которые Avito также может выводить
    # без приписки «Московская область».
    "лотошино",
    "малино",
    "монино",
    "нахабино",
    "оболенск",
    "селятино",
}

# В выдаче авито отдельные части Москвы могут быть показаны названием города,
# а не словом «Москва».
MOSCOW_CITY_LOCALITIES = {"зеленоград", "московский", "троицк", "щербинка"}

VOID_TAGS = {
    "area",
    "base",
    "br",
    "col",
    "embed",
    "hr",
    "img",
    "input",
    "link",
    "meta",
    "param",
    "source",
    "track",
    "wbr",
}

# Вёрстка карточек авито менялась, поэтому поддерживаем несколько
# семантических data-marker'ов для состояния товара. Если они не встретились,
# ниже остаётся консервативный fallback по тексту карточки.
CONDITION_MARKERS = {
    "item-badge",
    "item-condition",
    "item-specific-params",
    "item-status",
}


class FetchError(RuntimeError):
    """Страница недоступна или похожа на страницу ограничения доступа."""


class ParseError(RuntimeError):
    """Структура HTML не похожа на поисковую выдачу Avito."""


@dataclass(frozen=True)
class Listing:
    title: str
    price: int | None
    location: str
    condition: str
    url: str
    search_text: str


def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", unescape(value).replace("\xa0", " ")).strip()


def normalized_for_match(value: str) -> str:
    return normalize_text(value).lower().replace("ё", "е")


def parse_price(value: str) -> int | None:
    """Возвращает положительную цену числом или None.

    В разметке Avito значение ``0`` может служить заглушкой для неуказанной
    цены. Такая карточка не должна опережать реальные объявления в топ-5.
    """
    normalized = normalize_text(value)
    # При отсутствии schema.org-значения в карточке может быть одновременно
    # текущая и зачёркнутая цена. Берём первое явно указанное рублёвое
    # значение, а не склеиваем все цифры строки.
    ruble_values = re.findall(r"\d[\d\s\xa0]*\s*₽", normalized)
    price_text = ruble_values[0] if ruble_values else normalized
    digits = re.sub(r"\D", "", price_text)
    if not digits:
        return None
    price = int(digits)
    return price if price > 0 else None


def build_search_url(article: str) -> str:
    """Формирует публичный URL выдачи Москвы и Московской области.

    Параметр ``s=1`` запрашивает сортировку по возрастанию цены. Финальный
    порядок всё равно задаётся локально по числовой цене.
    """
    query = urlencode({"q": article, "s": SORT_BY_PRICE_ASCENDING})
    return f"{BASE_URL}/{REGION_SLUG}/{CATEGORY_SLUG}?{query}"


def canonical_url(value: str) -> str:
    """Убирает служебные query-параметры Avito для дедупликации."""
    parts = urlsplit(value)
    return urlunsplit((parts.scheme, parts.netloc, parts.path, "", ""))


def is_avito_listing_url(value: str) -> bool:
    """Проверяет, что ссылка ведёт на публичное объявление Avito."""
    parts = urlsplit(value)
    return parts.scheme in {"http", "https"} and parts.netloc.lower() in AVITO_HOSTS


def dedupe_key(value: str) -> str:
    """Возвращает ID объявления Avito, если он есть в URL.

    Объявление иногда приходит с разными query-параметрами или путём,
    содержащим другой город. Числовой ID в конце slug остаётся одинаковым,
    поэтому он надёжнее канонической ссылки для дедупликации.
    """
    path = urlsplit(value).path.rstrip("/")
    match = re.search(r"_(\d+)$", path)
    return f"avito-id:{match.group(1)}" if match else canonical_url(value)


def _contains_whole_term(value: str, term: str) -> bool:
    """Ищет название населённого пункта как отдельное слово или фразу."""
    return bool(
        re.search(
            rf"(?<![0-9a-zа-я]){re.escape(term)}(?![0-9a-zа-я])",
            value,
        )
    )


def is_moscow_or_oblast(location: str) -> bool:
    normalized = normalized_for_match(location)
    if not normalized:
        return False
    if _contains_whole_term(normalized, "москва"):
        return True
    if re.search(r"московская\s+(?:область|обл\.?)", normalized):
        return True
    return any(
        _contains_whole_term(normalized, city)
        for city in MOSCOW_OBLAST_CITIES | MOSCOW_CITY_LOCALITIES
    )


def is_new_condition(value: str) -> bool:
    # В актуальной карточке Avito статус выводится бейджем «Новое». Значение
    # должно быть явно указано: отсутствие статуса не трактуется как «Новое».
    normalized = normalized_for_match(value)
    has_new = bool(re.search(r"(?<![0-9a-zа-я])новое(?![0-9a-zа-я])", normalized))
    has_non_new = bool(
        re.search(
            r"(?<![0-9a-zа-я])(?:б\s*[/\\.]?\s*у|бывшее\s+в\s+употреблении|не\s+новое)(?![0-9a-zа-я])",
            normalized,
        )
    )
    return has_new and not has_non_new


class AvitoSearchParser(HTMLParser):
    """Извлекает карточки из хтмл выдачи через стабильные data-marker'ы.

    CSS-классы авито хешируются и часто меняются, поэтому намеренно не
    используются. хтмлпарсер из стандартной библиотеки достаточен для
    сохранённых страниц и не добавляет внешних зависимостей.
    """

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.items: list[dict[str, object]] = []
        self._current: dict[str, object] | None = None
        self._item_depth = 0
        self._captures: list[tuple[str, int]] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = {name: value or "" for name, value in attrs}
        marker = attributes.get("data-marker", "")

        if self._current is None:
            if marker == "item":
                self._current = {
                    "title": [],
                    "title_attr": "",
                    "price": [],
                    "price_meta": [],
                    "location": [],
                    "address": [],
                    "condition": [],
                    "all_text": [],
                    "url": "",
                }
                self._item_depth = 1
                self._captures = []
            return

        if tag not in VOID_TAGS:
            self._item_depth += 1

        if marker in {
            "item-title",
            "item-price",
            "item-price-value",
            "item-location",
            "item-address",
        } | CONDITION_MARKERS:
            self._captures.append((marker, self._item_depth))

        if marker == "item-title":
            if attributes.get("href"):
                self._current["url"] = attributes["href"]
            if attributes.get("title"):
                self._current["title_attr"] = attributes["title"]

        if tag == "meta" and attributes.get("itemprop") == "price":
            self._append("price_meta", attributes.get("content", ""))

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        self.handle_starttag(tag, attrs)
        if tag not in VOID_TAGS:
            self.handle_endtag(tag)

    def handle_data(self, data: str) -> None:
        if self._current is None or not data.strip():
            return

        self._append("all_text", data)
        active_markers = {marker for marker, _depth in self._captures}
        if "item-title" in active_markers:
            self._append("title", data)
        # `item-price-value` обычно вложен в `item-price`. Добавляем текст
        # только один раз, иначе «3 250 ₽» становится «3 250 3 250 ₽».
        if active_markers & {"item-price", "item-price-value"}:
            self._append("price", data)
        if "item-location" in active_markers:
            self._append("location", data)
        if "item-address" in active_markers:
            self._append("address", data)
        if active_markers & CONDITION_MARKERS:
            self._append("condition", data)

    def handle_endtag(self, tag: str) -> None:
        if self._current is None or tag in VOID_TAGS:
            return

        self._captures = [
            (marker, depth)
            for marker, depth in self._captures
            if depth != self._item_depth
        ]
        self._item_depth -= 1
        if self._item_depth == 0:
            self.items.append(self._current)
            self._current = None
            self._captures = []

    def close(self) -> None:
        super().close()
        # Незакрытая карточка означает повреждённый хтмл. Её не добавляем:
        # так не получится смешать данные двух объявлений.
        self._current = None
        self._captures = []

    def _append(self, field: str, value: str) -> None:
        if self._current is None:
            return
        cast_value = self._current[field]
        assert isinstance(cast_value, list)
        cast_value.append(value)


def _joined(raw: dict[str, object], field: str) -> str:
    parts = raw.get(field, [])
    assert isinstance(parts, list)
    return normalize_text(" ".join(str(part) for part in parts))


def parse_listings(html: str) -> list[Listing]:
    parser = AvitoSearchParser()
    parser.feed(html)
    parser.close()

    if not parser.items:
        normalized_html = normalized_for_match(html)
        no_results_markers = (
            "по вашему запросу ничего не найдено",
            "ничего не найдено",
            "объявлений не найдено",
            "объявления не найдены",
            "нет объявлений",
            "нет результатов",
        )
        if any(marker in normalized_html for marker in no_results_markers):
            return []
        raise ParseError("не удалось распознать карточки объявлений в HTML")

    listings: list[Listing] = []
    for raw in parser.items:
        title = _joined(raw, "title") or normalize_text(str(raw["title_attr"]))
        price = parse_price(_joined(raw, "price_meta"))
        if price is None:
            price = parse_price(_joined(raw, "price"))
        location = _joined(raw, "location") or _joined(raw, "address")
        all_text = _joined(raw, "all_text")
        condition_text = _joined(raw, "condition")
        condition = REQUIRED_CONDITION if is_new_condition(condition_text or all_text) else ""
        relative_url = normalize_text(str(raw["url"]))
        absolute_url = urljoin(BASE_URL, relative_url) if relative_url else ""
        if absolute_url and not is_avito_listing_url(absolute_url):
            absolute_url = ""
        listings.append(
            Listing(
                title=title,
                price=price,
                location=location,
                condition=condition,
                # Query-параметры выдачи не нужны для перехода к объявлению
                # и могут быть одноразовыми, поэтому сохраняем чистую ссылку.
                url=canonical_url(absolute_url) if absolute_url else "",
                search_text=all_text,
            )
        )
    return listings


def normalize_article(value: str) -> str:
    """Убирает разделители из артикула перед сравнением.

    Один и тот же номер может быть указан как ``233002F700`` или
    ``23300-2F700``. Для буквенно-цифровых артикулов это одно значение.
    """
    return re.sub(r"[^a-z0-9]", "", normalized_for_match(value))


def article_matches(listing: Listing, article: str) -> bool:
    """Проверяет, что артикул действительно присутствует в карточке.

    Avito может показывать связанные объявления по марке автомобиля, хотя
    нужного артикула в них нет. Одного поискового юрл недостаточно, поэтому
    артикул сверяется с текстом карточки после парсинга.
    """
    normalized_article = normalize_article(article)
    if not normalized_article:
        return False

    # Разделители внутри номера допустимы: «23300-2F700» и «233002F700» —
    # один артикул. Но соседние буквы или цифры означают другой номер,
    # например 223112R0200, и не должны давать ложное совпадение.
    separator = r"[^0-9a-zа-я]*"
    article_pattern = separator.join(re.escape(character) for character in normalized_article)
    return bool(
        re.search(
            rf"(?<![0-9a-zа-я]){article_pattern}(?![0-9a-zа-я])",
            normalized_for_match(listing.search_text),
        )
    )


def select_cheapest(listings: Iterable[Listing], article: str | None = None) -> list[Listing]:
    """Оставляет новые объявления нужного артикула Москвы/МО, максимум 5."""
    unique: dict[str, Listing] = {}
    for listing in listings:
        if not (
            listing.condition == REQUIRED_CONDITION
            and listing.price is not None
            and listing.url
            and is_moscow_or_oblast(listing.location)
            and (article is None or article_matches(listing, article))
        ):
            continue

        key = dedupe_key(listing.url)
        existing = unique.get(key)
        if existing is None or listing.price < existing.price:  # type: ignore[operator]
            unique[key] = listing

    return sorted(
        unique.values(),
        key=lambda listing: (listing.price if listing.price is not None else sys.maxsize, listing.url),
    )[:MAX_RESULTS_PER_ARTICLE]


def fetch_html(url: str, timeout: int) -> str:
    """Загружает публичную страницу одним запросом без повторов и секретов."""
    request = Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (compatible; AvitoMiniParser/1.0)",
            "Accept-Language": "ru-RU,ru;q=0.9",
        },
    )
    try:
        with urlopen(request, timeout=timeout) as response:  # noqa: S310 - URL is fixed to Avito.
            status = getattr(response, "status", 200)
            if status != 200:
                raise FetchError(f"HTTP {status}")
            html = response.read().decode("utf-8", errors="replace")
    except HTTPError as error:
        raise FetchError(f"HTTP {error.code}") from error
    except URLError as error:
        raise FetchError(f"сетевая ошибка: {error.reason}") from error
    except TimeoutError as error:
        raise FetchError("превышен таймаут запроса") from error

    page_text = normalized_for_match(html)
    block_markers = ("captcha", "проверка безопасности", "доступ ограничен")
    if any(marker in page_text for marker in block_markers) and 'data-marker="item"' not in html:
        raise FetchError("страница ограничена или содержит CAPTCHA")
    return html


def result_row(
    *,
    article: str,
    search_query: str,
    checked_at: str,
    status: str,
    source: str,
    listing: Listing | None = None,
    rank: int | None = None,
    error_message: str = "",
) -> dict[str, object]:
    return {
        "article": article,
        "search_query": search_query,
        "title": listing.title if listing else "",
        "price": listing.price if listing and listing.price is not None else "",
        "location": listing.location if listing else "",
        "condition": listing.condition if listing else "",
        "url": listing.url if listing else "",
        "price_rank": rank if rank is not None else "",
        "checked_at": checked_at,
        "status": status,
        "error_message": error_message,
        "source": source,
    }


def process_html(
    article: str,
    html: str,
    source: str,
    checked_at: str,
) -> list[dict[str, object]]:
    selected = select_cheapest(parse_listings(html), article=article)
    if not selected:
        return [
            result_row(
                article=article,
                search_query=article,
                checked_at=checked_at,
                status="не найдено",
                source=source,
            )
        ]
    return [
        result_row(
            article=article,
            search_query=article,
            checked_at=checked_at,
            status="найдено",
            source=source,
            listing=listing,
            rank=rank,
        )
        for rank, listing in enumerate(selected, start=1)
    ]


def process_article(
    article: str,
    source_mode: str,
    fixtures_dir: Path,
    timeout: int,
    checked_at: str,
) -> list[dict[str, object]]:
    """Обрабатывает один артикул и всегда возвращает хотя бы одну строку."""
    fixture_path = fixtures_dir / f"{article}.html"

    try:
        if source_mode == "fixtures":
            html = fixture_path.read_text(encoding="utf-8")
            return process_html(article, html, "fixture", checked_at)

        html = fetch_html(build_search_url(article), timeout)
        return process_html(article, html, "live", checked_at)
    except (OSError, UnicodeError, FetchError, ParseError) as error:
        return [
            result_row(
                article=article,
                search_query=article,
                checked_at=checked_at,
                status="ошибка",
                source="fixture" if source_mode == "fixtures" else "live",
                error_message=str(error),
            )
        ]


COLUMN_NAMES = [
    "article",
    "search_query",
    "title",
    "price",
    "location",
    "condition",
    "url",
    "price_rank",
    "checked_at",
    "status",
    "error_message",
    "source",
]

XLSX_HEADERS = [
    "Артикул",
    "Поисковый запрос",
    "Заголовок объявления",
    "Цена, ₽",
    "Город / регион",
    "Состояние",
    "Ссылка на объявление",
    "Место по цене",
    "Дата и время проверки",
    "Статус",
    "Описание ошибки",
    "Источник",
]

NAVY = "1F4E78"
BLUE = "5B9BD5"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EAF3F8"
LIGHT_GRAY = "F3F6F8"
GRID = "D9E2F3"
GREEN = "E2F0D9"
RED = "FCE4D6"
YELLOW = "FFF2CC"
WHITE = "FFFFFF"


def _as_excel_datetime(value: object) -> datetime | str:
    if not isinstance(value, str) or not value:
        return ""
    try:
        # XLSX не поддерживает timezone-aware datetime. В CSV уже сохранено
        # локальное время проверки, поэтому для Excel оставляем те же дату и
        # время, убирая только техническую информацию о часовом поясе.
        return datetime.fromisoformat(value).replace(tzinfo=None)
    except ValueError:
        return value


def _source_label(value: object) -> str:
    return {"live": "Публичная выдача", "fixture": "HTML-файл"}.get(str(value), str(value))


def _summary_timestamp(value: object) -> str:
    parsed = _as_excel_datetime(value)
    if isinstance(parsed, datetime):
        return parsed.strftime("%d.%m.%Y %H:%M")
    return str(parsed) if parsed else "—"


def _summary_note(rows: Iterable[dict[str, object]]) -> str:
    sources = {str(row.get("source", "")) for row in rows}
    if sources == {"fixture"}:
        return (
            "Отчёт сформирован по тестовым HTML-фикстурам; режим указан "
            "в столбце «Источник»."
        )
    if sources == {"live"}:
        return (
            "Отчёт отражает результаты публичной выдачи на момент проверки. "
            "Для перехода к объявлению используйте активную ссылку в листе «Результаты»."
        )
    return (
        "Отчёт содержит результаты из нескольких источников; для каждой строки "
        "проверьте значение в столбце «Источник»."
    )


def _status_fill(value: object) -> PatternFill:
    if value == "найдено":
        return PatternFill("solid", fgColor=GREEN)
    if value == "ошибка":
        return PatternFill("solid", fgColor=RED)
    return PatternFill("solid", fgColor=YELLOW)


def _set_border(cell, *, top: str = "thin", bottom: str = "thin") -> None:
    cell.border = Border(
        top=Side(style=top, color=GRID),
        bottom=Side(style=bottom, color=GRID),
        left=Side(style="thin", color=GRID),
        right=Side(style="thin", color=GRID),
    )


def write_xlsx(rows: list[dict[str, object]], output: Path) -> None:
    """Создаёт готовый для отправки Excel-отчёт с таблицей и сводкой."""
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Сводка"
    sheet = workbook.create_sheet("Результаты")
    # При открытии отчёта сразу показываем требуемую таблицу объявлений.
    workbook.active = workbook.index(sheet)

    for ws in (summary, sheet):
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 90

    # --- Лист с результатами ---
    last_column = get_column_letter(len(XLSX_HEADERS))
    sheet.merge_cells(f"A1:{last_column}1")
    sheet["A1"] = "Мониторинг объявлений Avito"
    sheet["A1"].font = Font(name="Aptos Display", size=18, bold=True, color=WHITE)
    sheet["A1"].fill = PatternFill("solid", fgColor=NAVY)
    sheet["A1"].alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[1].height = 32

    sheet.merge_cells(f"A2:{last_column}2")
    sheet["A2"] = (
        "Регион: Москва и Московская область  •  Состояние: только новое  •  "
        "Сортировка: по возрастанию цены"
    )
    sheet["A2"].font = Font(name="Aptos", size=10, color="44546A")
    sheet["A2"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    sheet["A2"].alignment = Alignment(vertical="center")
    sheet.row_dimensions[2].height = 22

    sheet.merge_cells(f"A4:{last_column}4")
    sheet["A4"] = "Результаты поиска"
    sheet["A4"].font = Font(name="Aptos", size=12, bold=True, color=NAVY)
    sheet["A4"].alignment = Alignment(vertical="center")
    sheet.row_dimensions[4].height = 22

    header_row = 6
    data_start_row = header_row + 1
    for col, header in enumerate(XLSX_HEADERS, start=1):
        cell = sheet.cell(header_row, col, header)
        cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        _set_border(cell, top="medium", bottom="medium")
    sheet.row_dimensions[header_row].height = 34

    previous_article = None
    for row_index, row in enumerate(rows, start=data_start_row):
        price = row["price"] if isinstance(row["price"], int) else None
        values = [
            row["article"],
            row["search_query"],
            row["title"],
            price,
            row["location"],
            row["condition"],
            row["url"],
            row["price_rank"] if isinstance(row["price_rank"], int) else None,
            _as_excel_datetime(row["checked_at"]),
            row["status"],
            row["error_message"],
            _source_label(row["source"]),
        ]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row_index, col, value)
            is_first_in_group = row["article"] != previous_article
            _set_border(cell, top="medium" if is_first_in_group else "thin")
            cell.font = Font(name="Aptos", size=10, color="1F1F1F")
            cell.alignment = Alignment(vertical="top", wrap_text=col in {3, 5, 7, 11})

        article_cell = sheet.cell(row_index, 1)
        article_cell.fill = PatternFill("solid", fgColor=PALE_BLUE)
        article_cell.font = Font(name="Aptos", size=10, bold=True, color=NAVY)
        sheet.cell(row_index, 4).number_format = '#,##0 "₽"'
        sheet.cell(row_index, 4).alignment = Alignment(horizontal="right", vertical="top")
        sheet.cell(row_index, 8).alignment = Alignment(horizontal="center", vertical="top")
        sheet.cell(row_index, 9).number_format = "dd.mm.yyyy hh:mm"
        sheet.cell(row_index, 9).alignment = Alignment(horizontal="center", vertical="top")
        sheet.cell(row_index, 10).alignment = Alignment(horizontal="center", vertical="top")
        sheet.cell(row_index, 10).fill = _status_fill(row["status"])
        sheet.cell(row_index, 10).font = Font(name="Aptos", size=10, bold=True, color="1F1F1F")

        url_cell = sheet.cell(row_index, 7)
        if url_cell.value:
            url_cell.hyperlink = str(url_cell.value)
            url_cell.style = "Hyperlink"
        sheet.row_dimensions[row_index].height = 34
        previous_article = row["article"]

    data_end_row = max(data_start_row, data_start_row + len(rows) - 1)
    if rows:
        table = Table(displayName="AvitoResults", ref=f"A{header_row}:{last_column}{data_end_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        # Фильтр уже входит в объект Excel-таблицы. Отдельный worksheet-level
        # AutoFilter на том же диапазоне не нужен и может быть по-разному
        # интерпретирован офисными приложениями.
        sheet.add_table(table)
        sheet.conditional_formatting.add(
            f"J{data_start_row}:J{data_end_row}",
            FormulaRule(formula=[f'$J{data_start_row}="найдено"'], fill=PatternFill("solid", fgColor=GREEN)),
        )

    widths = [17, 19, 44, 14, 22, 14, 50, 15, 22, 14, 28, 18]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = f"A{data_start_row}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_margins.left = 0.25
    sheet.page_margins.right = 0.25
    sheet.page_margins.top = 0.5
    sheet.page_margins.bottom = 0.5

    # --- Лист-сводка ---
    summary.merge_cells("A1:D1")
    summary["A1"] = "Сводка поиска объявлений"
    summary["A1"].font = Font(name="Aptos Display", size=18, bold=True, color=WHITE)
    summary["A1"].fill = PatternFill("solid", fgColor=NAVY)
    summary["A1"].alignment = Alignment(horizontal="left", vertical="center")
    summary.row_dimensions[1].height = 32

    found_rows = [row for row in rows if row["status"] == "найдено"]
    article_groups: dict[str, list[dict[str, object]]] = defaultdict(list)
    for row in found_rows:
        article_groups[str(row["article"])].append(row)
    checked_values = [str(row["checked_at"]) for row in rows if row.get("checked_at")]
    checked_at = _summary_timestamp(checked_values[0]) if checked_values else "—"

    cards = [
        ("A3:B5", "АРТИКУЛОВ", len(ARTICLES), LIGHT_BLUE),
        ("C3:D5", "НАЙДЕНО", len(found_rows), GREEN),
        ("A6:B8", "ОШИБОК", sum(row["status"] == "ошибка" for row in rows), RED),
        ("C6:D8", "ПРОВЕРЕНО", checked_at, PALE_BLUE),
    ]
    for cell_range, label, value, fill_color in cards:
        summary.merge_cells(cell_range)
        cell = summary[cell_range.split(":")[0]]
        cell.value = f"{label}\n{value}"
        cell.fill = PatternFill("solid", fgColor=fill_color)
        cell.font = Font(name="Aptos", size=13, bold=True, color=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        _set_border(cell, top="medium", bottom="medium")

    summary.merge_cells("A10:D10")
    summary["A10"] = "Результаты по артикулам"
    summary["A10"].font = Font(name="Aptos", size=12, bold=True, color=NAVY)
    summary["A10"].alignment = Alignment(vertical="center")
    summary.row_dimensions[10].height = 22

    summary_headers = ["Артикул", "Товар", "Найдено", "Минимальная цена, ₽"]
    for col, header in enumerate(summary_headers, start=1):
        cell = summary.cell(11, col, header)
        cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        _set_border(cell, top="medium", bottom="medium")
    summary.row_dimensions[11].height = 34

    for row_index, (article, product_name) in enumerate(ARTICLES.items(), start=12):
        group = article_groups.get(article, [])
        prices = [int(item["price"]) for item in group if isinstance(item["price"], int)]
        values = [article, product_name, len(group), min(prices) if prices else None]
        for col, value in enumerate(values, start=1):
            cell = summary.cell(row_index, col, value)
            cell.font = Font(name="Aptos", size=10, color="1F1F1F")
            cell.alignment = Alignment(vertical="center", wrap_text=col == 2)
            _set_border(cell)
        summary.cell(row_index, 1).fill = PatternFill("solid", fgColor=PALE_BLUE)
        summary.cell(row_index, 1).font = Font(name="Aptos", size=10, bold=True, color=NAVY)
        for col in (4,):
            summary.cell(row_index, col).number_format = '#,##0 "₽"'
            summary.cell(row_index, col).alignment = Alignment(horizontal="right", vertical="center")
        summary.row_dimensions[row_index].height = 38

    note_row = 12 + len(ARTICLES) + 2
    summary.merge_cells(f"A{note_row}:D{note_row + 1}")
    summary[f"A{note_row}"] = _summary_note(rows)
    summary[f"A{note_row}"].font = Font(name="Aptos", size=10, italic=True, color="666666")
    summary[f"A{note_row}"].fill = PatternFill("solid", fgColor=LIGHT_GRAY)
    summary[f"A{note_row}"].alignment = Alignment(wrap_text=True, vertical="center")
    _set_border(summary[f"A{note_row}"])
    summary.row_dimensions[note_row].height = 40

    for column, width in {"A": 13, "B": 26, "C": 12, "D": 20}.items():
        summary.column_dimensions[column].width = width
    summary.freeze_panes = "A11"
    summary.sheet_properties.pageSetUpPr.fitToPage = True

    output.parent.mkdir(parents=True, exist_ok=True)
    descriptor, temporary_name = tempfile.mkstemp(
        prefix=f".{output.stem}.", suffix=".xlsx", dir=output.parent
    )
    os.close(descriptor)
    temporary_output = Path(temporary_name)
    try:
        workbook.save(temporary_output)
        # Excel никогда не увидит частично записанный ZIP-файл: готовая книга
        # заменяет предыдущую версию одной файловой операцией.
        os.replace(temporary_output, output)
    finally:
        temporary_output.unlink(missing_ok=True)


def write_csv(rows: list[dict[str, object]], output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=COLUMN_NAMES)
        writer.writeheader()
        writer.writerows(rows)


def write_output(rows: list[dict[str, object]], output: Path) -> None:
    if output.suffix.lower() == ".xlsx":
        write_xlsx(rows, output)
        return
    if output.suffix.lower() == ".csv":
        write_csv(rows, output)
        return
    raise ValueError("Поддерживаются только файлы .xlsx и .csv")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Мини-парсер объявлений Avito")
    parser.add_argument(
        "--source",
        choices=("live", "fixtures"),
        default="live",
        help="Источник HTML: live (по умолчанию) или fixtures",
    )
    parser.add_argument(
        "--fixtures-dir",
        type=Path,
        default=Path("fixtures"),
        help="Папка с сохранёнными HTML-файлами",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("result.xlsx"),
        help="Путь к итоговому файлу .xlsx или .csv",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=15,
        help="Таймаут одного публичного HTTP-запроса в секундах",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.timeout <= 0:
        raise SystemExit("--timeout должен быть положительным числом")

    checked_at = datetime.now().astimezone().isoformat(timespec="seconds")
    rows: list[dict[str, object]] = []
    for article in ARTICLES:
        rows.extend(
            process_article(
                article=article,
                source_mode=args.source,
                fixtures_dir=args.fixtures_dir,
                timeout=args.timeout,
                checked_at=checked_at,
            )
        )

    write_output(rows, args.output)
    found = sum(1 for row in rows if row["status"] == "найдено")
    errors = sum(1 for row in rows if row["status"] == "ошибка")
    print(f"Готово: {args.output} (найдено: {found}, ошибок: {errors})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
