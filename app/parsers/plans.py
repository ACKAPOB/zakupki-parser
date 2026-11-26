from __future__ import annotations

import logging
import re
import time
from datetime import date

from bs4 import BeautifulSoup

from app.http_client import HttpError, safe_get
from app.parsers.common import parse_date, parse_price
from app.settings import settings

logger = logging.getLogger(__name__)

MONTHS = {
    "Январь": "01",
    "Февраль": "02",
    "Март": "03",
    "Апрель": "04",
    "Май": "05",
    "Июнь": "06",
    "Июль": "07",
    "Август": "08",
    "Сентябрь": "09",
    "Октябрь": "10",
    "Ноябрь": "11",
    "Декабрь": "12",
}


def build_search_params(search_query: str, year: int, page: int, page_size: int) -> dict:
    return {
        "morphology": "on",
        "search-filter": "Дате размещения",
        "structured": "true",
        "customerPlaceWithNested": "on",
        "sortBy": "BY_MODIFY_DATE",
        "sortDirection": "false",
        "pageNumber": str(page),
        "recordsPerPage": f"_{page_size}",
        "searchString": search_query,
        "fz44": "on",
        "fz223": "on",
        "actualPeriodRangeYearFrom": str(year),
    }


def extract_plan_info(block) -> dict | None:
    try:
        record: dict = {}
        header = block.find("div", class_="registry-entry__header-top__title")
        if header:
            values = [e.strip() for e in header.text.split("\n") if e.strip()]
            if len(values) >= 2:
                record["fz"] = values[0]
                record["type"] = values[1]
        number_block = block.find("div", class_="registry-entry__header-mid__number")
        if number_block:
            link_tag = number_block.find("a")
            if link_tag:
                href = link_tag.get("href", "")
                record["link"] = settings.base_url + href if href and not href.startswith("http") else href
                guid_match = re.search(r"guid=([a-f0-9-]+)", href or "", re.I)
                if guid_match:
                    record["guid"] = guid_match.group(1)
                number_text = link_tag.text.strip()
                match = re.search(r"№\s*([^\s]+)", number_text)
                if match:
                    record["number"] = match.group(1)
        body = block.find("div", class_="registry-entry__body")
        if body:
            name_block = body.find("div", class_="registry-entry__body-value")
            if name_block:
                record["name"] = re.sub(r"\s+", " ", name_block.text.strip())
            href_block = body.find("div", class_="registry-entry__body-href")
            if href_block:
                inn_match = re.search(r"ИНН\s*:\s*(\d+)|(\d{10,12})", href_block.text)
                if inn_match:
                    record["inn"] = inn_match.group(1) or inn_match.group(2)
                link_tag = href_block.find("a")
                if link_tag:
                    record["organization"] = link_tag.text.strip()
        right_block = block.find("div", class_="registry-entry__right-block")
        if right_block:
            data_block = right_block.find("div", class_="data-block")
            if data_block:
                for item in data_block.find_all("div", class_="data-block__item"):
                    title = item.find("div", class_="data-block__title")
                    value = item.find("div", class_="data-block__value")
                    if title and value:
                        title_text = title.text.strip()
                        if title_text == "Размещено":
                            record["published_date"] = parse_date(value.text)
                        elif title_text == "Обновлено":
                            record["updated_date"] = parse_date(value.text)
        return record if record.get("number") else None
    except Exception:
        return None


def search_plans(inn: str, year: int | None = None) -> list[dict]:
    year = year or settings.default_year
    all_plans: list[dict] = []
    found: set[str] = set()
    page = 1
    page_size = settings.page_size
    logger.info("Поиск планов ИНН %s, год %s", inn, year)
    while page <= settings.max_search_pages_plans:
        params = build_search_params(inn, year, page, page_size)
        response = safe_get(settings.search_plans_url, params)
        soup = BeautifulSoup(response.text, "html.parser")
        if page == 1:
            total_block = soup.find("div", class_="search-results__total")
            if total_block:
                logger.info("Найдено: %s", total_block.text.strip())
        blocks = soup.find_all("div", class_="search-registry-entry-block")
        if not blocks:
            break
        page_plans = []
        for block in blocks:
            plan = extract_plan_info(block)
            if not plan:
                continue
            if plan.get("inn") and plan.get("inn") != inn:
                continue
            if plan["number"] not in found:
                found.add(plan["number"])
                page_plans.append(plan)
        all_plans.extend(page_plans)
        pagination = soup.find("div", class_="search-results__pagination")
        next_link = pagination.find("a", title="Следующая страница") if pagination else None
        if not next_link:
            break
        page += 1
        time.sleep(1)
    return all_plans


def parse_placement(placement_text: str) -> dict:
    result = {"Срок размещения": "", "Способ закупки": ""}
    if not placement_text:
        return result
    term_match = re.search(r"Срок размещения:\s*([^\,]+)", placement_text)
    if term_match:
        term_text = term_match.group(1).strip()
        for month_name, month_num in MONTHS.items():
            if month_name.lower() in term_text.lower():
                year_match = re.search(r"(\d{4})", term_text)
                if year_match:
                    result["Срок размещения"] = f"{month_num}.{year_match.group(1)}"
                break
        if not result["Срок размещения"]:
            result["Срок размещения"] = term_text
    method_match = re.search(r"Способ закупки:\s*(.+?)(?:,|$)", placement_text)
    if method_match:
        result["Способ закупки"] = method_match.group(1).strip()
    return result


class BrowserSession:
    """Долгоживущий Playwright, как в рабочем final_parser_v6."""

    def __init__(self) -> None:
        self._pw = None
        self.browser = None
        self.context = None
        self.page = None
        self.used = 0

    def start(self) -> None:
        from playwright.sync_api import sync_playwright

        self.stop()
        self._pw = sync_playwright().start()
        self.browser = self._pw.chromium.launch(headless=settings.headless)
        self.context = self.browser.new_context(
            viewport={"width": 1920, "height": 1080},
            ignore_https_errors=True,
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
            ),
        )
        self.page = self.context.new_page()
        self.used = 0
        logger.info("Playwright запущен (headless=%s)", settings.headless)

    def ensure(self) -> None:
        if self.page is None or self.used >= settings.browser_recycle_every:
            self.start()

    def stop(self) -> None:
        for obj in (self.page, self.context, self.browser):
            if obj:
                try:
                    obj.close()
                except Exception:
                    pass
        self.page = self.context = self.browser = None
        if self._pw:
            try:
                self._pw.stop()
            except Exception:
                pass
            self._pw = None

    def close_modal(self) -> None:
        try:
            self.page.evaluate(
                """
                () => {
                    const modal = document.querySelector('#modal-customer');
                    const overlay = document.querySelector('.popupModalOverlay');
                    if (modal) modal.remove();
                    if (overlay) overlay.remove();
                }
                """
            )
            self.page.wait_for_timeout(300)
        except Exception:
            pass

    def get_pagination_info(self) -> tuple[int, int]:
        try:
            current = 1
            active = self.page.query_selector(".page__link_active span.link-text")
            if active:
                text = active.text_content().strip()
                if text.isdigit():
                    current = int(text)
            max_page = 1
            for link in self.page.query_selector_all("a.page__link span.link-text"):
                text = link.text_content().strip()
                if text.isdigit():
                    max_page = max(max_page, int(text))
            return current, max_page
        except Exception:
            return 1, 1

    def click_page(self, page_num: int) -> bool:
        try:
            self.close_modal()
            self.page.evaluate(f"_searchPurchasegoToPage({page_num})")
            self.page.wait_for_load_state("networkidle")
            self.page.wait_for_timeout(1500)
            self.close_modal()
            return True
        except Exception as exc:
            logger.error("Ошибка перехода на страницу %s: %s", page_num, exc)
            return False

    def fetch_position_details(self, position_link: str) -> dict:
        detail_page = None
        try:
            detail_page = self.context.new_page()
            detail_page.goto(position_link, wait_until="networkidle", timeout=30000)
            detail_page.wait_for_timeout(1000)
            details: dict = {}
            tables = detail_page.query_selector_all("table")
            for table in tables:
                rows = table.query_selector_all("tbody tr")
                for row in rows:
                    cells = row.query_selector_all("td")
                    if len(cells) >= 2:
                        key = cells[0].text_content().strip().lower()
                        value = cells[1].text_content().strip()
                        if key and value:
                            details[key] = value
            page_text = detail_page.content()
            patterns = [
                (r"ОКПД2[:\s]+([^\n<]+)", "ОКПД2"),
                (r"КТРУ[:\s]+([^\n<]+)", "КТРУ"),
                (r"(?:единица|ед\.? измерения|едизм)[:\s]+([^\n<]+)", "Единица измерения"),
                (r"(?:количество|объем)[:\s]+([^\n<]+)", "Количество"),
                (r"(?:срок.*?(?:поставки|исполнения|оказания))[:\s]+([^\n<]+)", "Срок"),
                (r"(?:место.*?(?:поставки|оказания|выполнения))[:\s]+([^\n<]+)", "Место"),
            ]
            for pattern, key in patterns:
                match = re.search(pattern, page_text, re.I)
                if match:
                    details[key] = match.group(1).strip()
            return details
        except Exception as exc:
            return {"_error": str(exc)[:200]}
        finally:
            if detail_page:
                try:
                    detail_page.close()
                except Exception:
                    pass

    def parse_positions_from_table(self, table_element) -> list[dict]:
        positions = []
        rows = table_element.query_selector_all("tbody tr")
        for i, row in enumerate(rows):
            try:
                cols = row.query_selector_all("td")
                if len(cols) < 2:
                    continue
                number = cols[1].text_content().strip()
                if not number or not number.isdigit():
                    continue
                name_col = cols[2] if len(cols) > 2 else None
                name = ""
                position_link = ""
                if name_col:
                    link = name_col.query_selector('a[href*="tru-plan/card/common-info.html"]')
                    if link:
                        href = link.get_attribute("href") or ""
                        if href:
                            position_link = settings.base_url + href if not href.startswith("http") else href
                        name = link.text_content().strip()
                    else:
                        name = name_col.text_content().strip()
                price_col = cols[3] if len(cols) > 3 else None
                price = parse_price(price_col.text_content().strip() if price_col else "0")
                placement_col = cols[4] if len(cols) > 4 else None
                placement = parse_placement(placement_col.text_content().strip() if placement_col else "")
                term_col = cols[5] if len(cols) > 5 else None
                term = term_col.text_content().strip() if term_col else ""
                customer = ""
                if i + 1 < len(rows):
                    next_cols = rows[i + 1].query_selector_all("td")
                    if len(next_cols) >= 3:
                        second_col = next_cols[1].text_content().strip()
                        if "заказчик" in second_col.lower():
                            customer = next_cols[2].text_content().strip()
                positions.append(
                    {
                        "number": number,
                        "name": name,
                        "price": price,
                        "Срок размещения": placement["Срок размещения"],
                        "Способ закупки": placement["Способ закупки"],
                        "term": term,
                        "customer": customer,
                        "position_link": position_link,
                        "details": {},
                    }
                )
            except Exception:
                continue
        return positions

    def extract_positions(self, plan: dict, skip_details: bool = False) -> tuple[list[dict], list[str]]:
        self.ensure()
        guid = plan.get("guid")
        if not guid:
            raise HttpError("GUID плана не найден")
        url = f"{settings.base_url}/epz/orderplan/purchase-plan/card/position-info.html?guid={guid}"
        last_exc: Exception | None = None
        for attempt in range(1, settings.max_retries + 1):
            try:
                if attempt > 1:
                    time.sleep(settings.delay_retry)
                self.page.goto(url, wait_until="networkidle", timeout=settings.page_load_timeout)
                self.page.wait_for_selector("table", timeout=settings.page_load_timeout)
                last_exc = None
                break
            except Exception as exc:
                last_exc = exc
                logger.warning("Загрузка плана %s попытка %s: %s", plan.get("number"), attempt, exc)
        if last_exc:
            raise HttpError(str(last_exc)[:200])
        self.close_modal()
        self.used += 1
        all_positions: list[dict] = []
        seen: set[str] = set()
        errors: list[str] = []
        _, max_page = self.get_pagination_info()
        if max_page > settings.max_pagination_pages:
            max_page = settings.max_pagination_pages
        long_term_processed = False
        for page_num in range(1, max_page + 1):
            if page_num > 1:
                if not self.click_page(page_num):
                    break
                self.page.wait_for_timeout(500)
            tables = self.page.query_selector_all("table")
            for table_idx, table in enumerate(tables):
                table_type = "Долгосрочная" if table_idx == 1 else "Основная"
                if table_type == "Долгосрочная" and page_num > 1 and long_term_processed:
                    continue
                positions = self.parse_positions_from_table(table)
                for pos in positions:
                    key = f"{table_type}|{pos['number']}"
                    if key in seen:
                        continue
                    seen.add(key)
                    pos["table_type"] = table_type
                    if not skip_details and pos.get("position_link"):
                        pos["details"] = self.fetch_position_details(pos["position_link"])
                        if "_error" in pos["details"]:
                            errors.append(f"Позиция #{pos['number']}: {pos['details']['_error']}")
                        time.sleep(settings.delay_after_position)
                    all_positions.append(pos)
                if table_type == "Долгосрочная":
                    long_term_processed = True
            if page_num < max_page:
                time.sleep(settings.delay_between_pages)
        all_positions.sort(key=lambda x: int(x["number"]))
        return all_positions, errors
