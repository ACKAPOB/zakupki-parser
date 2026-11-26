from __future__ import annotations

import logging
import re
from datetime import date, datetime

from bs4 import BeautifulSoup

from app.http_client import HttpError, safe_get
from app.parsers.common import parse_date, parse_price
from app.settings import settings

logger = logging.getLogger(__name__)


def build_search_params(inn: str, date_from: date, date_to: date, page: int, page_size: int) -> dict:
    return {
        "searchString": str(inn),
        "morphology": "on",
        "updateDateFrom": date_from.strftime("%d.%m.%Y"),
        "updateDateTo": date_to.strftime("%d.%m.%Y"),
        "sortBy": "ID",
        "sortDirection": "false",
        "recordsPerPage": f"_{page_size}",
        "pageNumber": str(page),
        "fz44": "on",
        "fz223": "on",
        "af": "on",
        "ca": "on",
        "pc": "on",
        "pa": "on",
        "showLotsInfoHidden": "false",
        "OrderPlacementSmallBusinessSubject": "on",
        "OrderPlacementRnpData": "on",
        "OrderPlacementExecutionRequirement": "on",
        "priceContractAdvantages44IdNameHidden": "%7B%7D",
        "priceContractAdvantages94IdNameHidden": "%7B%7D",
        "currencyIdGeneral": "-1",
        "selectedSubjectsIdNameHidden": "%7B%7D",
        "contractPriceCurrencyId": "-1",
        "budgetLevelIdNameHidden": "%7B%7D",
        "nonBudgetTypesIdNameHidden": "%7B%7D",
        "orderPlacement94_0": "0",
        "orderPlacement94_1": "0",
        "orderPlacement94_2": "0",
    }


def extract_purchase_info(block) -> dict | None:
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
                number_text = link_tag.text.strip()
                match = re.search(r"№\s*([^\s]+)", number_text)
                if match:
                    record["number"] = match.group(1)
                guid_match = re.search(r"noticeId=(\d+)", href or "")
                if guid_match:
                    record["notice_id"] = guid_match.group(1)
        stage_block = block.find("div", class_="registry-entry__header-mid__title")
        if stage_block:
            record["stage"] = stage_block.text.strip()
        body = block.find("div", class_="registry-entry__body")
        if body:
            name_block = body.find("div", class_="registry-entry__body-value")
            if name_block:
                record["name"] = re.sub(r"\s+", " ", name_block.text.strip())
            href_block = body.find("div", class_="registry-entry__body-href")
            if href_block:
                link_tag = href_block.find("a")
                if link_tag:
                    record["agency"] = link_tag.text.strip()
        right_block = block.find("div", class_="registry-entry__right-block")
        if right_block:
            price_block = right_block.find("div", class_="price-block__value")
            if price_block:
                record["price"] = parse_price(price_block.text)
            data_block = right_block.find("div", class_="data-block")
            if data_block:
                row = data_block.find("div", class_="row")
                if row:
                    for col in row.find_all("div", class_="col-6"):
                        title = col.find("div", class_="data-block__title")
                        value = col.find("div", class_="data-block__value")
                        if title and value:
                            title_text = title.text.strip()
                            date_val = parse_date(value.text)
                            if title_text == "Размещено":
                                record["published_date"] = date_val
                            elif title_text == "Обновлено":
                                record["updated_date"] = date_val
                end_title = data_block.find("div", class_="data-block__title", string="Окончание подачи заявок")
                if end_title:
                    end_value = end_title.find_next_sibling("div", class_="data-block__value")
                    if end_value:
                        record["end_date"] = parse_date(end_value.text)
        return record if record.get("number") else None
    except Exception as exc:
        logger.warning("Ошибка парсинга блока закупки: %s", exc)
        return None


def search_purchases(inn: str, date_from: date | None = None, date_to: date | None = None) -> list[dict]:
    year = settings.default_year
    date_from = date_from or date(year, 1, 1)
    date_to = date_to or date(year, 12, 31)
    all_purchases: list[dict] = []
    found_numbers: set[str] = set()
    page = 1
    page_size = settings.page_size
    logger.info("Поиск закупок ИНН %s за %s–%s", inn, date_from, date_to)
    while page <= settings.max_pages:
        params = build_search_params(inn, date_from, date_to, page, page_size)
        try:
            response = safe_get(settings.search_purchases_url, params)
        except HttpError as exc:
            logger.error("Не удалось получить страницу поиска %s: %s", page, exc)
            raise
        soup = BeautifulSoup(response.text, "html.parser")
        if page == 1:
            total_block = soup.find("div", class_="search-results__total")
            if total_block:
                logger.info("Найдено: %s", total_block.text.strip())
        blocks = soup.find_all("div", class_="search-registry-entry-block")
        if not blocks:
            break
        page_purchases = []
        for block in blocks:
            purchase = extract_purchase_info(block)
            if purchase and purchase.get("number") not in found_numbers:
                found_numbers.add(purchase["number"])
                page_purchases.append(purchase)
        all_purchases.extend(page_purchases)
        logger.info("Страница %s: %s записей (всего %s)", page, len(page_purchases), len(all_purchases))
        if len(page_purchases) < page_size:
            break
        pagination = soup.find("ul", class_="pages") or soup.find("div", class_="search-results__pagination")
        if pagination:
            next_js = pagination.find("a", href=lambda h: h and re.search(rf"goToPage\({page + 1}\)", str(h)))
            if not next_js:
                next_link = pagination.find("a", href=lambda h: h and f"pageNumber={page + 1}" in str(h))
                if not next_link:
                    break
        page += 1
    return all_purchases


def parse_lot_list(html: str) -> list[dict]:
    lots: list[dict] = []
    soup = BeautifulSoup(html, "html.parser")
    seen = set()

    for table in soup.find_all("table"):
        for row in table.find_all("tr"):
            link = row.find("a", href=re.compile(r"lotGuid="))
            cells = row.find_all("td")
            if link:
                href = link.get("href", "")
                m = re.search(r"lotGuid=([a-f0-9-]+)", href, re.I)
                if m and m.group(1) not in seen:
                    seen.add(m.group(1))

                    # ← ЧИСТИМ номер лота: только цифры, макс 64 символа
                    raw_number = cells[0].get_text(" ", strip=True) if cells else ""
                    m_num = re.search(r"\d+", raw_number)
                    lot_number = m_num.group(0)[:64] if m_num else ""

                    lots.append({
                        "lot_guid":   m.group(1),
                        "lot_number": lot_number,
                        "lot_name":   link.get_text(" ", strip=True),
                    })

    if not lots:
        for link in soup.find_all("a", href=re.compile(r"lot-info\.html")):
            href = link.get("href", "")
            m = re.search(r"lotGuid=([a-f0-9-]+)", href, re.I)
            if m and m.group(1) not in seen:
                seen.add(m.group(1))
                lots.append({
                    "lot_guid":   m.group(1),
                    "lot_number": "",
                    "lot_name":   link.get_text(" ", strip=True),
                })

    return lots

def parse_lot_info(html: str) -> dict:
    info: dict = {}
    soup = BeautifulSoup(html, "html.parser")
    data_blocks = soup.find_all("div", class_="data-block__item")
    for block in data_blocks:
        title = block.find("div", class_="data-block__title")
        value = block.find("div", class_="data-block__value")
        if not title or not value:
            continue
        title_text = title.text.strip().lower()
        value_text = value.text.strip()
        if "номер плана" in title_text and "позиции" not in title_text:
            info["plan_number"] = value_text
        elif "номер позиции плана" in title_text:
            info["plan_position_number"] = value_text
        elif "начальная" in title_text and "цена" in title_text:
            info["initial_price"] = parse_price(value_text)
        elif "период планирования" in title_text:
            info["planning_period"] = value_text
        elif "размещено" in title_text:
            info["published_date"] = parse_date(value_text)
        elif "обновлено" in title_text:
            info["updated_date"] = parse_date(value_text)
        elif "номер лота" in title_text:
            info["lot_number"] = value_text
        elif "наименование предмета" in title_text:
            info["lot_name"] = value_text
        elif "место поставки" in title_text and "субъект" in title_text:
            info["delivery_region"] = value_text
        elif "место поставки" in title_text and "адрес" in title_text:
            info["delivery_address"] = value_text
    page_text = soup.get_text()
    if "plan_number" not in info:
        m = re.search(r"Номер плана[:\s]+(\d+)", page_text)
        if m:
            info["plan_number"] = m.group(1)
    if "plan_position_number" not in info:
        m = re.search(r"Номер позиции плана[:\s]+(\d+)", page_text)
        if m:
            info["plan_position_number"] = m.group(1)
    return info


def extract_notice_guid(html: str) -> str | None:
    soup = BeautifulSoup(html, "html.parser")
    lot_link = soup.find("a", href=re.compile(r"lot-list\.html|lot-info\.html|noticeGuid="))
    if lot_link:
        href = lot_link.get("href", "")
        m = re.search(r"noticeGuid=([a-f0-9-]+)", href, re.I)
        if m:
            return m.group(1)
    m = re.search(r'noticeGuid["\s:=]+["\']?([a-f0-9-]+)["\']?', html, re.I)
    return m.group(1) if m else None


def lot_list_url(purchase_number: str, notice_guid: str, fz_type: str) -> str:
    kind = "notice44" if "44" in (fz_type or "") else "notice223"
    return (
        f"{settings.base_url}/epz/order/notice/{kind}/lot-list.html"
        f"?purchaseNoticeNumber={purchase_number}&noticeGuid={notice_guid}"
    )


def lot_info_url(lot_guid: str, notice_guid: str, purchase_number: str, fz_type: str) -> str:
    kind = "notice44" if "44" in (fz_type or "") else "notice223"
    return (
        f"{settings.base_url}/epz/order/notice/{kind}/lot/lot-info.html"
        f"?lotGuid={lot_guid}&purchaseNoticeGuid={notice_guid}&purchaseNoticeNumber={purchase_number}"
    )


def fetch_purchase_lots(purchase: dict) -> tuple[str | None, list[dict]]:
    link = purchase.get("link") or ""
    number = purchase.get("number") or ""
    fz_type = purchase.get("fz") or ""
    if not link:
        raise HttpError("Нет ссылки на закупку")
    page = safe_get(link)
    notice_guid = extract_notice_guid(page.text)
    if not notice_guid:
        raise HttpError("noticeGuid не найден")
    import time

    time.sleep(settings.delay_between_lots)
    lot_page = safe_get(lot_list_url(number, notice_guid, fz_type))
    lots = parse_lot_list(lot_page.text)
    details: list[dict] = []
    for lot in lots:
        time.sleep(settings.delay_between_lots)
        info_page = safe_get(lot_info_url(lot["lot_guid"], notice_guid, number, fz_type))
        info = parse_lot_info(info_page.text)
        info.update(lot)
        info["purchase_number"] = number
        info["notice_guid"] = notice_guid
        details.append(info)
    return notice_guid, details
