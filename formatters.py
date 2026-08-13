from __future__ import annotations

import json
from html import escape
from typing import Any

from app.security import excel_safe_text
from app.stock_availability import (
    enum_code,
    optional_bool,
    stock_availability_label,
    stock_physical_quantity,
    stock_restriction_reason,
    stock_sellable_quantity,
)

STATUS_KEYS = ("status", "state", "productStatus", "skuStatus", "availability")
FBO_LOSS_BALANCE_FIELDS = (
    "quantityActive",
    "quantityAdditional",
    "quantityOnPhotoStudio",
    "quantityArchived",
    "quantitySold",
    "quantityReturned",
    "quantityDefected",
    "quantityPending",
)


def extract_items(data: Any) -> list[Any]:
    if isinstance(data, list):
        return data
    if not isinstance(data, dict):
        return []
    for key in (
        "payload", "content", "items", "products", "productList", "shopProducts", "data",
        "result", "rows", "orders", "orderItems", "elements", "values",
    ):
        value = data.get(key)
        if isinstance(value, list):
            return value
        if isinstance(value, dict):
            nested = extract_items(value)
            if nested:
                return nested
    return []


def pick(obj: Any, *keys: str, default: Any = "—") -> Any:
    if not isinstance(obj, dict):
        return default
    lower_map = {str(k).lower(): k for k in obj.keys()}
    for key in keys:
        actual = lower_map.get(key.lower())
        if actual is not None:
            value = obj.get(actual)
            if value not in (None, ""):
                return value
    for value in obj.values():
        if isinstance(value, dict):
            found = pick(value, *keys, default=None)
            if found not in (None, ""):
                return found
    return default


def _localized_text_value(value: Any) -> str:
    if isinstance(value, str):
        return " ".join(value.split())
    if isinstance(value, dict):
        lower_map = {str(key).lower(): key for key in value}
        for key in (
            "producttitle",
            "productname",
            "skutitle",
            "skuname",
            "title",
            "name",
            "value",
            "text",
            "label",
        ):
            actual = lower_map.get(key)
            if actual is None:
                continue
            text = _localized_text_value(value.get(actual))
            if text:
                return text
    return ""


def _walk_localization_dicts(
    value: Any,
    depth: int = 0,
    *,
    max_depth: int = 5,
    skip_nested_keys: frozenset[str] = frozenset(),
):
    """Yield nested mappings without following an unbounded API payload."""
    if depth > max_depth:
        return
    if isinstance(value, dict):
        yield value
        for key, nested in value.items():
            normalized_key = "".join(character for character in str(key).lower() if character.isalnum())
            if normalized_key in skip_nested_keys:
                continue
            if isinstance(nested, (dict, list)):
                yield from _walk_localization_dicts(
                    nested,
                    depth + 1,
                    max_depth=max_depth,
                    skip_nested_keys=skip_nested_keys,
                )
    elif isinstance(value, list):
        for nested in value:
            if isinstance(nested, (dict, list)):
                yield from _walk_localization_dicts(
                    nested,
                    depth + 1,
                    max_depth=max_depth,
                    skip_nested_keys=skip_nested_keys,
                )


def _explicit_localized_text(
    obj: Any,
    *,
    lang: str,
    stems: tuple[str, ...],
    max_depth: int = 5,
    skip_nested_keys: frozenset[str] = frozenset(),
    include_translation_containers: bool = True,
) -> str:
    """Read common localized field shapes returned by Uzum services.

    Seller API deployments have used both direct fields (``titleUz``) and
    translation containers (``translations.uz.title``).  Supporting both keeps
    reports language-correct while the canonical ``productTitle`` fallback
    remains compatible with older responses.
    """
    target = "uz" if str(lang or "").lower().startswith("uz") else "ru"
    locale_keys = (
        (target, f"{target}-uz", f"{target}_uz", "uz-uz", "uz_latn")
        if target == "uz"
        else (target, f"{target}-ru", f"{target}_ru", "ru-ru", "ru_cyrl")
    )
    direct_names = {
        f"{stem}{suffix}".lower()
        for stem in stems
        for suffix in (
            target,
            target.upper(),
            target.capitalize(),
            f"_{target}",
            f"-{target}",
        )
    }
    translation_containers = {
        "translations",
        "translation",
        "localizations",
        "localization",
        "localizedtitles",
        "producttitles",
        "skutitles",
        "titles",
        "names",
        "i18n",
    }

    for mapping in _walk_localization_dicts(
        obj,
        max_depth=max_depth,
        skip_nested_keys=skip_nested_keys,
    ):
        lower_map = {str(key).lower(): key for key in mapping}
        for field_name in direct_names:
            actual = lower_map.get(field_name)
            if actual is not None:
                text = _localized_text_value(mapping.get(actual))
                if text and text not in {"-", "—"}:
                    return text

        if not include_translation_containers:
            continue
        for container_name in translation_containers:
            actual_container = lower_map.get(container_name)
            if actual_container is None:
                continue
            container = mapping.get(actual_container)
            if isinstance(container, dict):
                container_keys = {str(key).lower(): key for key in container}
                for locale_key in locale_keys:
                    actual_locale = container_keys.get(locale_key.lower())
                    if actual_locale is None:
                        continue
                    text = _localized_text_value(container.get(actual_locale))
                    if text and text not in {"-", "—"}:
                        return text
            elif isinstance(container, list):
                for entry in container:
                    if not isinstance(entry, dict):
                        continue
                    entry_keys = {str(key).lower(): key for key in entry}
                    locale_value = ""
                    for locale_field in ("lang", "language", "locale", "code"):
                        actual_locale_field = entry_keys.get(locale_field)
                        if actual_locale_field is not None:
                            locale_value = str(entry.get(actual_locale_field) or "").lower()
                            break
                    if locale_value not in {key.lower() for key in locale_keys}:
                        continue
                    text = _localized_text_value(entry)
                    if text and text not in {"-", "—"}:
                        return text
    return ""


def localized_product_title(
    obj: Any,
    lang: str = "ru",
    *,
    default: Any = "—",
    include_generic: bool = True,
) -> str:
    """Return the product-card title in the requested interface language."""
    explicit = _explicit_localized_text(
        obj,
        lang=lang,
        stems=("productTitle", "productName"),
        skip_nested_keys=frozenset(
            {
                "sku",
                "skus",
                "skulist",
                "variant",
                "variants",
                "offers",
            }
        ),
    )
    if not explicit:
        # Some endpoints use a generic localized title at the row root.  Do
        # not recurse here: a nested SKU title must never replace the product
        # card name in a client-facing report.
        explicit = _explicit_localized_text(
            obj,
            lang=lang,
            stems=("title", "name"),
            max_depth=0,
        )
    if explicit:
        return explicit
    value = pick(obj, "productTitle", "productName", default=None)
    if value in (None, "", "-", "—") and include_generic:
        value = pick(obj, "title", "name", default=None)
    text = _localized_text_value(value)
    if text and text not in {"-", "—"}:
        return text
    return str(default if default not in (None, "") else "—")


def localized_sku_title(
    obj: Any,
    lang: str = "ru",
    *,
    default: Any = "—",
) -> str:
    """Return a localized variant/SKU title when Uzum supplies one."""
    explicit = _explicit_localized_text(
        obj,
        lang=lang,
        stems=("skuTitle", "skuName", "skuFullTitle", "offerName"),
    )
    if explicit:
        return explicit
    value = pick(
        obj,
        "skuTitle",
        "skuFullTitle",
        "skuName",
        "offerName",
        default=None,
    )
    text = _localized_text_value(value)
    if text and text not in {"-", "—"}:
        return text
    return str(default if default not in (None, "") else "—")


def compact_json_preview(obj: Any, limit: int = 700) -> str:
    text = json.dumps(obj, ensure_ascii=False, indent=2, default=str)
    return text if len(text) <= limit else text[:limit] + "\n..."


def normalize_value(value: Any) -> Any:
    if value is None:
        return "—"
    if isinstance(value, dict):
        for key in ("value", "text", "name", "title", "label"):
            v = value.get(key)
            if v not in (None, ""):
                return v
        return json.dumps(value, ensure_ascii=False, default=str)
    if isinstance(value, list):
        simple = [normalize_value(v) for v in value]
        return ", ".join(str(v) for v in simple if v not in (None, "", "—")) or "—"
    return value


def excel_value(value: Any) -> str | int | float:
    value = normalize_value(value)
    if value is None or value == "—":
        return ""
    if isinstance(value, (int, float, str)):
        return excel_safe_text(value)
    return excel_safe_text(
        json.dumps(value, ensure_ascii=False, default=str)
    )


def to_number(value: Any) -> float | None:
    value = normalize_value(value)
    if value in (None, "", "—"):
        return None
    try:
        return float(value)
    except Exception:
        return None


def clean_num(value: float | int | None) -> str:
    if value is None:
        return "—"
    try:
        value = float(value)
        return str(int(value)) if value.is_integer() else str(value)
    except Exception:
        return str(value)


def format_money(value: Any) -> str:
    value = normalize_value(value)
    if value in (None, "—", ""):
        return "—"
    try:
        return f"{float(value):,.0f}".replace(",", " ")
    except Exception:
        return escape(str(value))


def safe(value: Any) -> str:
    return escape(str(normalize_value(value)))


def find_status(obj: Any) -> str | None:
    value = normalize_value(pick(obj, *STATUS_KEYS, default=None))
    if value not in (None, "", "—"):
        return str(value)
    if isinstance(obj, dict):
        for k, v in obj.items():
            if str(k).lower() in {"value", "text"} and isinstance(v, str) and (
                "STOCK" in v.upper() or v.upper() in {"ACTIVE", "INACTIVE"}
            ):
                return v
            if isinstance(v, (dict, list)):
                nested = find_status(v)
                if nested:
                    return nested
    elif isinstance(obj, list):
        for v in obj:
            nested = find_status(v)
            if nested:
                return nested
    return None


def status_display(value: Any, lang: str = "ru") -> str:
    value = normalize_value(value)
    code = enum_code(value)
    mapping = {
        "NO_SKU": ("нет SKU", "SKU yo‘q"),
        "IN_STOCK": ("в продаже", "sotuvda"),
        "OUT_OF_STOCK": ("нет в наличии", "qoldiq yo‘q"),
        "READY_TO_SEND": ("готовится к публикации", "nashrga tayyorlanmoqda"),
        "SENT": ("отправлен на проверку", "tekshiruvga yuborilgan"),
        "RUN_OUT": ("нет в наличии", "qoldiq yo‘q"),
        "BLOCKED": ("заблокирован", "bloklangan"),
        "SKU_BLOCKED": ("SKU заблокирован", "SKU bloklangan"),
        "ARCHIVED": ("в архиве", "arxivda"),
        "DELETED": ("удалён", "o‘chirilgan"),
        "PERM_BANNED": ("заблокирован навсегда", "doimiy bloklangan"),
        "NOT_READY_TO_SEND": ("не готов к публикации", "nashrga tayyor emas"),
        "ACTIVE": ("активен", "faol"),
        "INACTIVE": ("неактивен", "faol emas"),
        "NOT_MODERATED": ("не прошёл модерацию", "moderatsiyadan o‘tmagan"),
        "MODERATED": ("модерация пройдена", "moderatsiyadan o‘tgan"),
        "ON_MODERATION": ("на модерации", "moderatsiyada"),
        "HAS_COMPLAINTS": ("есть жалобы", "shikoyatlar bor"),
        "ON_PREMODERATION": ("на премодерации", "dastlabki moderatsiyada"),
    }
    labels = mapping.get(code)
    if labels is None:
        return str(value)
    return labels[1] if str(lang or "ru").lower().startswith("uz") else labels[0]


def first_number(obj: dict[str, Any], *keys: str) -> float | None:
    for key in keys:
        if key in obj:
            n = to_number(obj.get(key))
            if n is not None:
                return n
    lower_map = {str(k).lower(): k for k in obj.keys()}
    for key in keys:
        actual = lower_map.get(key.lower())
        if actual is not None:
            n = to_number(obj.get(actual))
            if n is not None:
                return n
    return None


def derive_fbo_missing_quantity(
    sku: dict[str, Any],
) -> tuple[float | None, bool, float | None, float | None]:
    """Return a conservative loss gap from a complete Uzum SKU stock balance.

    A positive Uzum ``quantityMissing`` always wins.  When that deprecated
    counter is absent or zero, a gap is promoted only if every documented FBO
    counter is present, non-negative and integer-valued. ``quantityReturned``
    is a subset of ``quantitySold`` (the API also exposes its percentage of
    sold units), so the terminal sales state is ``sold - returned``. Returned
    units can be present in an active/archived/defected stock state again;
    keeping gross sales would count them twice. Incomplete or inconsistent
    rows therefore fail closed instead of inventing a loss.
    """

    official = first_number(sku, "quantityMissing")
    if official is not None and official > 0:
        return official, False, None, None

    created = first_number(sku, "quantityCreated")
    values = {
        field: first_number(sku, field) for field in FBO_LOSS_BALANCE_FIELDS
    }
    if created is None or any(value is None for value in values.values()):
        return official, False, None, None

    numeric_values = {
        field: float(value)
        for field, value in values.items()
        if value is not None
    }
    all_values = [float(created), *numeric_values.values()]
    if any(value < 0 or not value.is_integer() for value in all_values):
        return official, False, None, None

    sold = numeric_values["quantitySold"]
    returned = numeric_values["quantityReturned"]
    if returned > sold:
        return official, False, float(created), None
    accounted = (sold - returned) + sum(
        value
        for field, value in numeric_values.items()
        if field not in {"quantitySold", "quantityReturned"}
    )
    if accounted > float(created):
        return official, False, float(created), accounted

    gap = float(created) - accounted
    if gap <= 0:
        return official, False, float(created), accounted
    return gap, True, float(created), accounted


def format_shop_line(shop: Any) -> str:
    shop_id = pick(shop, "id", "shopId", "sellerId", "organizationId")
    title = pick(shop, "title", "name", "shopTitle", "organizationName", "legalName")
    return f"• ID: `{safe(shop_id)}` — {safe(title)}"


def flatten_sku_rows(
    products: list[Any],
    *,
    lang: str = "ru",
) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for product in products:
        if not isinstance(product, dict):
            continue
        product_id = product.get("productId") or product.get("id")
        product_title = localized_product_title(product, lang)
        product_status_raw = product.get("status") or product.get("productStatus")
        product_status = enum_code(product_status_raw) or find_status(product)
        product_status_title = pick(product_status_raw, "title", default="")
        product_status_description = pick(
            product_status_raw,
            "description",
            default="",
        )
        moderation_raw = product.get("moderationStatus")
        moderation_status = enum_code(moderation_raw)
        moderation_status_title = pick(moderation_raw, "title", default="")
        has_any_sku_blocked = optional_bool(
            pick(moderation_raw, "hasAnySkuBlocked", default=None)
        )
        category = pick(product, "category", default="—")
        product_commission = first_number(product, "commission")
        if product_commission is None and isinstance(product.get("commissionDto"), dict):
            commission_dto = product["commissionDto"]
            minimum = first_number(commission_dto, "minCommission")
            maximum = first_number(commission_dto, "maxCommission")
            # A range is not an exact SKU rate.  It is safe only when both
            # documented bounds are equal; otherwise the SKU value below must
            # be present before compensation can be calculated.
            if minimum is not None and maximum is not None and minimum == maximum:
                product_commission = minimum
        sku_list = product.get("skuList")
        if not isinstance(sku_list, list):
            continue
        for sku in sku_list:
            if not isinstance(sku, dict):
                continue
            raw_sku = dict(sku)
            missing, missing_derived, balance_created, balance_accounted = (
                derive_fbo_missing_quantity(raw_sku)
            )
            if missing_derived and missing is not None:
                raw_sku["quantityMissing"] = int(missing)
                raw_sku["_sellerProMissingDerived"] = True
                raw_sku["_sellerProMissingSource"] = "calculated_fbo_balance"
                raw_sku["_sellerProMissingCreated"] = int(balance_created or 0)
                raw_sku["_sellerProMissingAccounted"] = int(balance_accounted or 0)

            sku_block_reason = sku.get("skuBlockReason")
            total = first_number(sku, "quantityAvailable", "quantityActive", "availableQuantity", "availableAmount", "quantity")
            active = first_number(sku, "quantityActive", "quantityAvailable")
            fbs = first_number(sku, "quantityFbs", "fbsQuantity", "quantityDbs", "dbsQuantity")
            additional = first_number(sku, "quantityAdditional")
            explicit_fbo = first_number(sku, "quantityFbo", "quantityFBO", "fboQuantity", "quantityWarehouse", "warehouseQuantity")
            total_n = total if total is not None else 0.0
            fbs_n = fbs if fbs is not None else 0.0
            if explicit_fbo is not None:
                fbo = explicit_fbo
            elif total is not None:
                fbo = max(total_n - fbs_n, 0.0)
            else:
                fbo = None
            sku_status = enum_code(sku.get("status") or sku.get("skuStatus"))
            if not sku_status:
                sku_status = product_status
            sku_product_title = _explicit_localized_text(
                sku,
                lang=lang,
                stems=("productTitle", "productName"),
                skip_nested_keys=frozenset(
                    {"sku", "skus", "skulist", "variant", "variants", "offers"}
                ),
                include_translation_containers=False,
            )
            if not sku_product_title:
                sku_product_title = (
                    product_title
                    if product_title not in {"", "-", "—"}
                    else localized_product_title(
                        sku,
                        lang,
                        default="—",
                        include_generic=False,
                    )
                )
            sku_title = localized_sku_title(sku, lang)
            rows.append({
                "product_id": product_id,
                "sku_id": sku.get("skuId") or sku.get("id"),
                "barcode": sku.get("barcode"),
                "seller_item_code": sku.get("sellerItemCode") or sku.get("article"),
                "product_title": sku_product_title,
                "sku_title": sku_title,
                "sku_full_title": localized_sku_title(
                    sku,
                    lang,
                    default=sku_title,
                ),
                "category": category,
                "price": sku.get("price") or sku.get("marketPrice"),
                "market_price": sku.get("marketPrice"),
                "commission": (
                    first_number(sku, "commission")
                    if first_number(sku, "commission") is not None
                    else product_commission
                ),
                # Financial/catalog fields documented by Uzum Seller OpenAPI.
                # Keep purchasePrice separate from the sale price: silently
                # substituting ``price`` here would overstate seller profit.
                "purchase_price": to_number(sku.get("purchasePrice")),
                "ikpu": sku.get("ikpu"),
                "paid_storage_price_item": to_number(sku.get("paidStoragePriceItem")),
                "paid_storage_amount": to_number(sku.get("paidStorageAmount")),
                "paid_storage": bool(sku.get("pstorage")),
                "paid_storage_dimensional_group": sku.get("paidStorageDimensionalGroup"),
                "total": total,
                "active": active,
                "fbo": fbo,
                "fbs": fbs,
                "additional": additional,
                "sold": first_number(sku, "quantitySold"),
                "returned": first_number(sku, "quantityReturned"),
                "missing": missing,
                "missing_derived": missing_derived,
                "missing_source_hint": (
                    "calculated_fbo_balance" if missing_derived else "quantityMissing"
                ),
                "defected": first_number(sku, "quantityDefected"),
                "pending": first_number(sku, "quantityPending"),
                "status": sku_status,
                "product_status": product_status,
                "product_status_title": product_status_title,
                "product_status_description": product_status_description,
                "moderation_status": moderation_status,
                "moderation_status_title": moderation_status_title,
                "has_any_sku_blocked": has_any_sku_blocked,
                "sku_blocked": optional_bool(sku.get("blocked")),
                "archived": optional_bool(sku.get("archived")),
                "blocking_reason": sku.get("blockingReason") or "",
                "sku_block_reason_title": pick(
                    sku_block_reason,
                    "title",
                    default="",
                ),
                "sku_block_reason_message": pick(
                    sku_block_reason,
                    "message",
                    default="",
                ),
                "sku_block_reason_date": pick(
                    sku_block_reason,
                    "date",
                    default="",
                ),
                "raw": raw_sku,
            })
    return rows


def get_stock_number(product: Any) -> float | None:
    if isinstance(product, dict) and isinstance(product.get("skuList"), list):
        total = 0.0
        found = False
        for sku in product["skuList"]:
            if isinstance(sku, dict):
                n = first_number(sku, "quantityAvailable", "quantityActive")
                if n is not None:
                    total += n
                    found = True
        return total if found else None
    return None


def format_product_line(product: Any) -> str:
    product_id = pick(product, "productId", "id")
    title = pick(product, "title", "name", "productTitle", default="—")
    status = find_status(product)
    sku_rows = flatten_sku_rows([product]) if isinstance(product, dict) else []
    if sku_rows:
        total = sum((r["total"] or 0) for r in sku_rows if r["total"] is not None)
        fbo = sum((r["fbo"] or 0) for r in sku_rows if r["fbo"] is not None)
        fbs = sum((r["fbs"] or 0) for r in sku_rows if r["fbs"] is not None)
        price = sku_rows[0].get("price")
        return (
            f"• `{safe(product_id)}` — {safe(title)}\n"
            f"Цена: {format_money(price)} сум | FBO: {safe(clean_num(fbo))} | "
            f"FBS/DBS: {safe(clean_num(fbs))} | Итого: {safe(clean_num(total))}"
            + (f" | Статус: {safe(status_display(status))}" if status else "")
        )
    price = pick(product, "price", "sellPrice", "fullPrice", "currentPrice", "skuPrice", default="—")
    return f"• `{safe(product_id)}` — {safe(title)}\nЦена: {format_money(price)} сум" + (
        f" | Статус: {safe(status_display(status))}" if status else ""
    )


def format_sku_stock_line(
    row: dict[str, Any],
    mode: str = "all",
    *,
    lang: str = "ru",
) -> str:
    uz = str(lang or "ru").lower().startswith("uz")
    sku_id = row.get("sku_id")
    title = str(row.get("product_title") or "—").strip()
    variant = str(row.get("sku_full_title") or row.get("sku_title") or "").strip()
    if variant.casefold() == title.casefold() or variant in {"-", "—"}:
        variant = ""
    price = row.get("price")
    fbo = stock_physical_quantity(row, "fbo")
    fbs = stock_physical_quantity(row, "fbs")
    total = stock_physical_quantity(row, "total")
    sellable_fbo = stock_sellable_quantity(row, "fbo")
    sellable_fbs = stock_sellable_quantity(row, "fbs")
    sellable_total = stock_sellable_quantity(row, "total")
    unavailable_total = max(0.0, total - sellable_total)
    if mode == "fbo":
        unavailable_display = max(0.0, fbo - sellable_fbo)
        stock_part = (
            f"FBO omborida: {safe(clean_num(fbo))} | Sotuvga: {safe(clean_num(sellable_fbo))}"
            if uz
            else f"На складе FBO: {safe(clean_num(fbo))} | Доступно: {safe(clean_num(sellable_fbo))}"
        )
    elif mode == "fbs":
        unavailable_display = max(0.0, fbs - sellable_fbs)
        stock_part = (
            f"FBS/DBS omborida: {safe(clean_num(fbs))} | Sotuvga: {safe(clean_num(sellable_fbs))}"
            if uz
            else f"На складе FBS/DBS: {safe(clean_num(fbs))} | Доступно: {safe(clean_num(sellable_fbs))}"
        )
    else:
        unavailable_display = unavailable_total
        stock_part = (
            f"Omborda: FBO {safe(clean_num(fbo))} | FBS/DBS {safe(clean_num(fbs))} | "
            f"jami {safe(clean_num(total))}\n"
            f"Sotuvga mavjud: <b>{safe(clean_num(sellable_total))}</b>"
            if uz
            else f"Физически на складе: FBO {safe(clean_num(fbo))} | FBS/DBS {safe(clean_num(fbs))} | "
            f"всего {safe(clean_num(total))}\n"
            f"Доступно к продаже: <b>{safe(clean_num(sellable_total))}</b>"
        )
    if unavailable_display > 0:
        stock_part += (
            f" | Sotuvga mavjud emas: <b>{safe(clean_num(unavailable_display))}</b>"
            if uz
            else f" | Недоступно к продаже: <b>{safe(clean_num(unavailable_display))}</b>"
        )
    details = []
    if variant:
        details.append(
            f"Variant: {safe(variant)}"
            if uz
            else f"Вариант: {safe(variant)}"
        )
    if sku_id not in (None, "", "-", "—"):
        details.append(f"SKU ID: <code>{safe(sku_id)}</code>")
    details_line = ("\n" + " | ".join(details)) if details else ""
    availability = stock_availability_label(row, lang)
    reason = stock_restriction_reason(row)
    reason_line = (
        (
            f"\nSabab: {safe(reason[:220])}"
            if uz
            else f"\nПричина: {safe(reason[:220])}"
        )
        if reason and unavailable_display > 0
        else ""
    )
    return (
        f"• <b>{safe(title)}</b>{details_line}\n"
        f"{stock_part}\n"
        + (
            f"Holat: <b>{safe(availability)}</b> | Narx: {format_money(price)} so‘m"
            if uz
            else f"Статус: <b>{safe(availability)}</b> | Цена: {format_money(price)} сум"
        )
        + reason_line
    )


def format_order_line(order: Any, *, lang: str = "ru") -> str:
    order_id = pick(order, "id", "orderId", "customerOrderId", "number")
    status = pick(order, "status", "orderStatus")
    created_at = pick(order, "createdAt", "creationDate", "date", "dateCreated")
    total = pick(order, "total", "totalPrice", "price", "amount", default="—")
    uz = str(lang).lower().startswith("uz")
    status_code = str(normalize_value(status) or "").strip().upper()
    status_labels = {
        "CREATED": ("Ожидает сборки", "Yig‘ish kutilmoqda"),
        "PACKING": ("Собирается", "Yig‘ilmoqda"),
        "DELIVERING": ("Передаётся Uzum", "Uzum’ga topshirilmoqda"),
        "DELIVERED": ("Передан Uzum", "Uzum’ga topshirildi"),
        "COMPLETED": ("Завершён", "Yakunlandi"),
        "CANCELED": ("Отменён", "Bekor qilindi"),
        "CANCELLED": ("Отменён", "Bekor qilindi"),
        "RETURNED": ("Возвращён", "Qaytarildi"),
    }
    status_ru, status_uz = status_labels.get(
        status_code,
        (safe(status), safe(status)),
    )
    if uz:
        return (
            f"• Buyurtma <code>{safe(order_id)}</code>\n"
            f"  Holat: <b>{status_uz}</b> | Yaratildi: {safe(created_at)} | "
            f"Summa: {format_money(total)} so‘m"
        )
    return (
        f"• Заказ <code>{safe(order_id)}</code>\n"
        f"  Статус: <b>{status_ru}</b> | Создан: {safe(created_at)} | "
        f"Сумма: {format_money(total)} сум"
    )
