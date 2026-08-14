from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterable, Mapping
from typing import Any


def install_identity(legacy: Any) -> dict[str, Any]:
    """Install the R55/R59 SKU aliases on the R65 legacy module."""
    original_aliases = legacy._aliases
    original_catalog = legacy._catalog
    original_invoice_items = legacy._invoice_items

    def add(out: list[str], prefix: str, value: Any, *, normal: bool = False) -> None:
        text = legacy._normal_text(value) if normal else legacy._identifier(value)
        if text and text not in {"-", "—"}:
            alias = f"{prefix}:{text}"
            if alias not in out:
                out.append(alias)

    def titles(source: Mapping[str, Any]) -> list[str]:
        out: list[str] = []
        for field in ("skuFullTitle", "sku_full_title", "skuTitle", "sku_title", "c"):
            value = legacy._normal_text(legacy._first(source, field))
            if value and value not in out:
                out.append(value)
        return out

    def chars(source: Mapping[str, Any]) -> list[str]:
        out: list[str] = []

        def collect(value: Any) -> None:
            if isinstance(value, Mapping):
                for nested in value.values():
                    collect(nested)
                return
            if isinstance(value, (list, tuple, set)):
                for nested in value:
                    collect(nested)
                return
            text = legacy._normal_text(value)
            if not text:
                return
            values = [text]
            values.extend(part.strip() for part in text.replace(";", "|").replace(",", "|").split("|"))
            for part in list(values):
                for sep in (":", "="):
                    if sep in part:
                        values.append(part.split(sep, 1)[1].strip())
            for item in values:
                if item and item not in out:
                    out.append(item)

        for field in ("skuCharValue", "sku_char_value", "characteristics"):
            collect(legacy._first(source, field))
        return out

    def aliases(source: Mapping[str, Any]) -> tuple[str, ...]:
        out = list(original_aliases(source))
        sku_titles = titles(source)
        for title in sku_titles:
            add(out, "title", title)
        product_id = legacy._identifier(legacy._first(source, "productId", "product_id"))
        if product_id:
            add(out, "product", product_id)
            for title in sku_titles:
                add(out, "productsku", f"{product_id}|{title}")
            for value in chars(source):
                add(out, "productchar", f"{product_id}|{value}")
        product_title = legacy._normal_text(legacy._first(source, "productTitle", "product_title"))
        if product_title:
            for title in sku_titles:
                add(out, "titlesku", f"{product_title}|{title}")
        return tuple(out)

    def candidates(
        all_aliases: Iterable[str],
        alias_index: Mapping[str, set[str]],
        prefixes: tuple[str, ...],
    ) -> set[str]:
        out: set[str] = set()
        for alias in all_aliases:
            if alias.startswith(prefixes):
                out.update(alias_index.get(alias, set()))
        return out

    def resolve(
        source: Mapping[str, Any],
        alias_index: Mapping[str, set[str]],
    ) -> tuple[str | None, bool]:
        all_aliases = aliases(source)
        strong_aliases = [a for a in all_aliases if a.startswith(("sku:", "barcode:", "seller:"))]
        strong = candidates(all_aliases, alias_index, ("sku:", "barcode:", "seller:"))
        if len(strong) == 1:
            return next(iter(strong)), False
        if len(strong) > 1:
            return None, True
        if strong_aliases:
            return None, False
        product_aliases = [a for a in all_aliases if a.startswith("product:")]
        if product_aliases and not candidates(all_aliases, alias_index, ("product:",)):
            return None, False
        ambiguous = False
        for prefix in ("productsku:", "productchar:", "titlesku:", "photo:", "title:", "product:"):
            found = candidates(all_aliases, alias_index, (prefix,))
            if len(found) == 1:
                return next(iter(found)), False
            if len(found) > 1:
                ambiguous = True
        return None, ambiguous

    def catalog(
        products: Iterable[Any],
        *,
        language: str,
    ) -> tuple[dict[str, dict[str, Any]], dict[str, set[str]], int]:
        rows = [item for item in products if isinstance(item, dict)]
        result, index, conflicts = original_catalog(rows, language=language)
        enhanced: dict[str, set[str]] = defaultdict(set)
        for alias, keys in index.items():
            enhanced[alias].update(keys)
        for key, item in result.items():
            source = dict(item.get("raw") or {})
            source.update(
                product_id=item.get("product_id"),
                product_title=item.get("product_title"),
                sku_id=item.get("sku_id"),
                barcode=item.get("barcode"),
                seller_item_code=item.get("seller_item_code"),
                sku_full_title=item.get("sku_full_title"),
                sku_title=item.get("sku_title"),
            )
            current = list(item.get("aliases") or [])
            for alias in aliases(source):
                enhanced[alias].add(key)
                if alias not in current:
                    current.append(alias)
            item["aliases"] = current
        return result, enhanced, conflicts

    def invoice_items(record: Mapping[str, Any]) -> Iterable[Mapping[str, Any]]:
        for item in original_invoice_items(record):
            copied = dict(item)
            if legacy._first(copied, "skuId", "sku_id") is None:
                invoice_id = legacy._first(copied, "id")
                if invoice_id is not None:
                    copied["skuId"] = invoice_id
            yield copied

    legacy._aliases = aliases
    legacy._catalog = catalog
    legacy._resolve_alias = resolve
    legacy._invoice_items = invoice_items
    return {"catalog": catalog, "resolve": resolve, "invoice_items": invoice_items}
