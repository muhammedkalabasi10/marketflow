# -*- coding: utf-8 -*-
"""
Trendyol ürün sayfasındaki ürün bilgilerini okuyup, kullanıcının verdiği
Trendyol toplu ürün yükleme Excel şablonundaki "Ürünlerinizi Burada Listeleyin"
sayfasına satır ekler.

Spyder / PyCharm / VS Code / normal Python yorumlayıcısı ile çalıştırılabilir.
Komut satırı argümanı istemez; program açılınca gerekli bilgileri sırayla sorar.

Gereksinim:
    pip install openpyxl

Özet akış:
    1) Kullanıcı tek URL veya alt alta URL içeren .txt dosyası seçer.
    2) Excel .xlsx dosya yolu alınır.
    3) Sevkiyat süresi alınır.
    4) Her URL yalnızca kendi sayfasındaki renk, beden ve görsellerle okunur.
    5) Diğer renkler otomatik tahmin edilmez; her renk için kullanıcı ayrı URL verir.
    6) Model kodu ürün adında net yoksa kullanıcıdan istenir.
"""

from __future__ import annotations

import difflib
import html as html_lib
import json
import re
import sys
import time
import unicodedata
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin, urlparse
from urllib.request import Request, urlopen

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


# -----------------------------------------------------------------------------
# Kullanıcı tarafından sık değiştirilecek varsayılanlar
# -----------------------------------------------------------------------------
DEFAULT_MODEL_PREFIX = "dv"
DEFAULT_STOCK = 20
DEFAULT_DESI = 0.5
DEFAULT_OTV = 0
DEFAULT_FETCH_ALL_COLORS = False  # V7: Diğer renkler otomatik keşfedilmez; her renk için ayrı URL gerekir.
DEFAULT_INCLUDE_OUT_OF_STOCK = False
DEFAULT_ADD_MISSING_SIZE_ROWS = False

TARGET_SHEET_ALIASES = [
    "Ürünlerinizi Burada Listeleyin",
    "Ürünlerinizi_burada_listeleyin",
    "Urunlerinizi Burada Listeleyin",
    "Urunlerinizi_burada_listeleyin",
]
LOOKUP_SHEET_ALIASES = ["Urun_Ozellik_Bilgileri", "Ürün Özellik Bilgileri"]

COLOR_WORDS = {
    "siyah", "beyaz", "ekru", "bej", "ten", "kirmizi", "kırmızı", "bordo",
    "lacivert", "mavi", "gri", "antrasit", "pembe", "mor", "yesil", "yeşil",
    "zumrut", "zümrüt", "sari", "sarı", "turuncu", "kahverengi", "vizyon",
    "fume", "füme", "mint", "lila", "krem", "haki", "somon", "gold", "gümüş",
    "gumus", "asorti", "karisik", "karışık", "cok", "çok", "renkli",
}
GENERIC_PRODUCT_WORDS = {
    "kadin", "kadın", "erkek", "unisex", "cocuk", "çocuk", "bebek", "paket", "tek",
    "adet", "li", "lu", "lü", "lı", "ve", "ile", "icin", "için", "sezon", "mevsim",
    "trendyol", "yorumlari", "yorumları", "fiyati", "fiyatı", "fiyat",
}


@dataclass
class ParsedProduct:
    url: str = ""
    product_id: str = ""
    product_group_id: str = ""
    product_code: str = ""
    name: str = ""
    title: str = ""
    brand: str = ""
    category_id: str = ""
    category_name: str = ""
    gender: str = ""
    color: str = ""
    web_color: str = ""
    tax: Optional[float] = None
    currency: str = "TRY"
    images: List[str] = field(default_factory=list)
    attributes: Dict[str, str] = field(default_factory=dict)
    variants: List[Dict[str, Any]] = field(default_factory=list)
    merchant: Dict[str, Any] = field(default_factory=dict)
    schema_description: str = ""
    related_urls: List[str] = field(default_factory=list)
    embedded_color_products: List["ParsedProduct"] = field(default_factory=list)
    model_base: str = ""


@dataclass
class ProgramConfig:
    url: str
    xlsx_path: str
    out_path: str
    sevkiyat_suresi: int
    html_file: str = ""
    model_prefix: str = DEFAULT_MODEL_PREFIX
    stock: int = DEFAULT_STOCK
    desi: Any = DEFAULT_DESI
    otv: Any = DEFAULT_OTV
    fetch_all_colors: bool = DEFAULT_FETCH_ALL_COLORS
    include_out_of_stock: bool = DEFAULT_INCLUDE_OUT_OF_STOCK
    add_missing_size_rows: bool = DEFAULT_ADD_MISSING_SIZE_ROWS
    fuzzy_validation: bool = False
    fill_producer_from_merchant: bool = False
    only_merchant_variants: bool = False
    master_model_code: str = ""
    sevkiyat_tipi: str = ""
    source_mode: str = "url"
    urls: List[str] = field(default_factory=list)
    manual_field_values: Dict[str, Any] = field(default_factory=dict)  # GUI'de kullanıcının ek kolonlara verdiği varsayılan değerler
    model_resolver: Any = None  # GUI gibi input() kullanmayan arayüzler için model kodu sorucu


@dataclass
class ValidationResult:
    value: Any
    warning: Optional[str] = None


# -----------------------------------------------------------------------------
# Metin yardımcıları
# -----------------------------------------------------------------------------
def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    text = text.replace("İ", "I").replace("ı", "i")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.casefold()
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def compact_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", normalize_text(value))


def clean_code(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", normalize_text(value))


def slug_tokens(text: str) -> List[str]:
    text = normalize_text(text)
    parts = re.split(r"[^a-z0-9]+", text)
    tokens = []
    for token in parts:
        if not token or len(token) <= 1:
            continue
        if token in {compact_key(x) for x in COLOR_WORDS}:
            continue
        if token in {compact_key(x) for x in GENERIC_PRODUCT_WORDS}:
            continue
        tokens.append(token)
    return tokens


def is_likely_model_token(token: str) -> bool:
    """Ürün adında gerçek model koduna benzeyen parçayı ayıklar.

    Kabul örnekleri: ersk100, br114, yi1635, kc1051
    Red örnekleri: 12li, 4mevsim, 40-44, 75b gibi beden/paket ifadeleri.
    """
    token = clean_code(token)
    if not token or not re.search(r"[a-z]", token) or not re.search(r"\d", token):
        return False
    if re.match(r"^\d", token):
        return False
    if re.fullmatch(r"\d+(li|lu|lu|li|li|adet|cift|çift)?", token):
        return False
    # 75b / 80c gibi sütyen bedenlerini model sanma.
    if re.fullmatch(r"\d{2,3}[a-z]{1,2}", token):
        return False
    # En az 2 harfle başlayıp sonra rakam içeren yapı model için daha güvenlidir.
    return bool(re.fullmatch(r"[a-z]{2,}[a-z0-9]*\d+[a-z0-9]*", token))


def normalize_model_base_input(raw: str, product: "ParsedProduct", config: "ProgramConfig") -> str:
    """Kullanıcı yanlışlıkla dv/marka eklediyse model gövdesine indirger."""
    value = clean_code(raw)
    prefix = clean_code(config.model_prefix)
    brand = clean_code(product.brand)
    if prefix and value.startswith(prefix):
        value = value[len(prefix):]
    if brand and value.startswith(brand):
        value = value[len(brand):]
    return value


def color_abbrev(color: str) -> str:
    key = compact_key(color)
    mapping = {
        "siyah": "siy",
        "beyaz": "bey",
        "ekru": "ekr",
        "bej": "bej",
        "ten": "ten",
        "kirmizi": "kir",
        "bordo": "bor",
        "lacivert": "lac",
        "mavi": "mav",
        "gri": "gri",
        "antrasit": "ant",
        "pembe": "pem",
        "mor": "mor",
        "yesil": "yes",
        "zumrut": "zum",
        "sari": "sar",
        "turuncu": "tur",
        "kahverengi": "kah",
        "cokrenkli": "mix",
        "karisik": "mix",
        "asorti": "aso",
    }
    return mapping.get(key, key[:3] if key else "")


# -----------------------------------------------------------------------------
# HTML / Trendyol okuma
# -----------------------------------------------------------------------------
def fetch_html(url: str, timeout: int = 25) -> str:
    req = Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
        },
    )
    try:
        with urlopen(req, timeout=timeout) as resp:
            raw = resp.read()
            charset = resp.headers.get_content_charset() or "utf-8"
            return raw.decode(charset, errors="ignore")
    except HTTPError as exc:
        raise RuntimeError(f"URL alınamadı. HTTP {exc.code}: {url}") from exc
    except URLError as exc:
        raise RuntimeError(f"URL alınamadı: {exc.reason}") from exc


def decode_json_after_assignment(text: str, marker: str) -> Optional[dict]:
    idx = text.find(marker)
    if idx < 0:
        return None
    fragment = html_lib.unescape(text[idx + len(marker):]).lstrip()
    try:
        data, _ = json.JSONDecoder().raw_decode(fragment)
        return data if isinstance(data, dict) else None
    except json.JSONDecodeError:
        return None


def parse_ld_json_blocks(text: str) -> List[dict]:
    blocks = re.findall(
        r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>',
        text,
        flags=re.I | re.S,
    )
    out: List[dict] = []
    for block in blocks:
        raw = html_lib.unescape(block).strip()
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        if isinstance(data, list):
            out.extend([x for x in data if isinstance(x, dict)])
        elif isinstance(data, dict):
            out.append(data)
    return out


def first_product_schema(ld_blocks: List[dict]) -> dict:
    for item in ld_blocks:
        typ = item.get("@type")
        if typ in {"Product", "ProductGroup"}:
            return item
    return {}


def safe_get(dct: Dict[str, Any], path: Iterable[str], default: Any = None) -> Any:
    cur: Any = dct
    for part in path:
        if not isinstance(cur, dict):
            return default
        cur = cur.get(part)
    return cur if cur is not None else default


def parse_price(price_obj: Any) -> Tuple[Optional[float], Optional[float]]:
    """(satış_fiyatı, piyasa/orijinal_fiyat) döndürür."""
    if price_obj is None:
        return None, None
    if isinstance(price_obj, (int, float)):
        return float(price_obj), float(price_obj)
    if isinstance(price_obj, str):
        normalized = price_obj.replace("TL", "").strip().replace(".", "").replace(",", ".")
        match = re.search(r"\d+(?:\.\d+)?", normalized)
        if match:
            val = float(match.group(0))
            return val, val
        return None, None
    if not isinstance(price_obj, dict):
        return None, None

    def val(obj: Any) -> Optional[float]:
        if isinstance(obj, dict):
            return val(obj.get("value") or obj.get("price") or obj.get("text"))
        if isinstance(obj, (int, float)):
            return float(obj)
        if isinstance(obj, str):
            s = obj.replace("TL", "").strip().replace(".", "").replace(",", ".")
            m = re.search(r"\d+(?:\.\d+)?", s)
            return float(m.group(0)) if m else None
        return None

    selling = (
        val(price_obj.get("discountedPrice"))
        or val(price_obj.get("sellingPrice"))
        or val(price_obj.get("value"))
        or val(price_obj.get("text"))
    )
    original = val(price_obj.get("originalPrice")) or val(price_obj.get("rrp")) or selling
    return selling, original



def product_id_from_url(url: str) -> str:
    """Trendyol URL sonundaki -p-<id> bölümünden ürün id'sini çıkarır."""
    if not url:
        return ""
    m = re.search(r"-p-(\d+)", url)
    return m.group(1) if m else ""


def normalize_color_name(color: Any) -> str:
    """JSON-LD içinde küçük harfle gelen renkleri Excel'e daha okunur yazar."""
    text = str(color or "").strip()
    if not text:
        return ""
    mapping = {
        "siyah": "Siyah",
        "beyaz": "Beyaz",
        "bej": "Bej",
        "ekru": "Ekru",
        "ten": "Ten",
        "lacivert": "Lacivert",
        "gri": "Gri",
        "bordo": "Bordo",
        "kirmizi": "Kırmızı",
        "kırmızı": "Kırmızı",
    }
    return mapping.get(normalize_text(text), text[:1].upper() + text[1:])


def size_values_from_ld(size_obj: Any) -> List[str]:
    if size_obj is None:
        return [""]
    if isinstance(size_obj, list):
        vals = [str(x).strip() for x in size_obj if str(x).strip()]
        return vals or [""]
    text = str(size_obj).strip()
    return [text] if text else [""]


def is_ld_variant_in_stock(item: Dict[str, Any]) -> bool:
    availability = str(safe_get(item, ["offers", "availability"], ""))
    if not availability:
        return True
    return "instock" in compact_key(availability)


def ld_hasvariant_to_products(seed: ParsedProduct, ld_schema: Dict[str, Any]) -> List[ParsedProduct]:
    """
    Trendyol bazı sayfalarda renk seçeneklerini canlı HTML'deki ProductGroup.hasVariant
    alanına koyuyor. Bu alan okunmazsa sadece ana renk satırı oluşur.
    """
    raw_variants = ld_schema.get("hasVariant") or []
    if isinstance(raw_variants, dict):
        raw_variants = [raw_variants]
    if not isinstance(raw_variants, list):
        return []

    out: List[ParsedProduct] = []
    seed_pid = seed.product_id or product_id_from_url(seed.url)
    seed_group = seed.product_group_id or seed_pid

    for item in raw_variants:
        if not isinstance(item, dict):
            continue
        offer = item.get("offers") if isinstance(item.get("offers"), dict) else {}
        item_url = str(offer.get("url") or item.get("url") or "").strip()
        item_pid = str(item.get("sku") or product_id_from_url(item_url) or "").strip()
        color = normalize_color_name(item.get("color")) or seed.color or seed.web_color
        sizes = size_values_from_ld(item.get("size"))
        price = offer.get("price") or offer.get("priceSpecification")
        image = item.get("image")
        images = [str(image)] if isinstance(image, str) and image else list(seed.images)

        # Seed ürün zaten ana sayfadan ayrıntılı okunduğu için tekrar kopyalamıyoruz.
        if item_pid and seed_pid and item_pid == seed_pid:
            continue

        attrs = dict(seed.attributes)
        if color:
            attrs["Renk"] = color

        variants = []
        for size in sizes:
            variants.append({
                "value": size,
                "beautifiedValue": size,
                "inStock": is_ld_variant_in_stock(item),
                # JSON-LD sku Trendyol content id'dir; barkod değildir. Barkod boş bırakılırsa
                # Barkod kolonunda program stok kodu mantığıyla otomatik benzersiz kod üretir.
                "barcode": "",
                "itemNumber": item_pid,
                "price": price,
                "_source": "json_ld_hasVariant",
            })

        out.append(ParsedProduct(
            url=item_url or seed.url,
            product_id=item_pid,
            product_group_id=seed_group,
            product_code=seed.product_code,
            name=str(item.get("name") or seed.name).strip(),
            title=str(item.get("name") or seed.title).strip(),
            brand=safe_get(item, ["brand", "name"]) or seed.brand,
            category_id=seed.category_id,
            category_name=seed.category_name,
            gender=seed.gender,
            color=color,
            web_color=color,
            tax=seed.tax,
            currency=seed.currency,
            images=images,
            attributes=attrs,
            variants=variants,
            merchant=seed.merchant,
            schema_description=str(item.get("description") or seed.schema_description or ""),
            related_urls=[],
        ))

    return out

def parse_trendyol_product(html_text: str, url: str = "", only_merchant_variants: bool = False) -> ParsedProduct:
    props = decode_json_after_assignment(html_text, 'window["__envoy__SHARED_PROPS"]=')
    ld_schema = first_product_schema(parse_ld_json_blocks(html_text))

    if not props and not ld_schema:
        raise RuntimeError(
            "Trendyol ürün verisi bulunamadı. Sayfa HTML'i eksik, bot korumasına takılmış veya sayfa yapısı değişmiş olabilir."
        )

    product = props.get("product", {}) if props else {}
    attrs: Dict[str, str] = {}

    for item in product.get("attributes", []) or []:
        key = safe_get(item, ["key", "name"])
        value = safe_get(item, ["value", "name"])
        if key and value is not None:
            attrs[str(key).strip()] = str(value).strip()

    for item in ld_schema.get("additionalProperty", []) or []:
        key = item.get("name")
        value = item.get("unitText") or item.get("value")
        if key and value is not None and str(key).strip() not in attrs:
            attrs[str(key).strip()] = str(value).strip()

    brand = (
        safe_get(product, ["brand", "name"])
        or safe_get(product, ["webBrand", "name"])
        or safe_get(ld_schema, ["brand", "name"])
        or ld_schema.get("manufacturer")
        or ""
    )
    raw_name = product.get("name") or ld_schema.get("name") or ""
    title = str(raw_name).strip()
    if brand and title and not compact_key(title).startswith(compact_key(brand)):
        title = f"{brand} {title}"

    images = product.get("images") or []
    if not images:
        image_obj = ld_schema.get("image")
        if isinstance(image_obj, dict):
            content_url = image_obj.get("contentUrl")
            if isinstance(content_url, list):
                images = content_url
            elif content_url:
                images = [content_url]
        elif isinstance(image_obj, list):
            images = image_obj
        elif isinstance(image_obj, str):
            images = [image_obj]
    images = [str(x) for x in images if x]

    color = attrs.get("Renk") or safe_get(product, ["slicingAttributes", "DsmColor"]) or ld_schema.get("color") or ""
    web_color = safe_get(product, ["englishTranslation", "webColorName"]) or color

    merchant_listing = product.get("merchantListing", {}) or {}
    root_variants = product.get("variants") or []
    if only_merchant_variants and merchant_listing.get("variants"):
        root_by_item = {v.get("itemNumber"): v for v in root_variants if isinstance(v, dict)}
        variants = []
        for mv in merchant_listing.get("variants", []) or []:
            merged = dict(root_by_item.get(mv.get("itemNumber"), {}))
            merged.update({k: v for k, v in mv.items() if v is not None})
            variants.append(merged)
    else:
        variants = [v for v in root_variants if isinstance(v, dict)]

    # Root variantlarda fiyat/barkod yoksa winnerVariant / merchant variant ile zenginleştir.
    winner = merchant_listing.get("winnerVariant") or {}
    merchant_by_item = {}
    for mv in merchant_listing.get("variants", []) or []:
        if isinstance(mv, dict):
            merchant_by_item[mv.get("itemNumber")] = mv
    enriched_variants: List[Dict[str, Any]] = []
    for v in variants:
        item_no = v.get("itemNumber")
        merged = dict(v)
        if item_no in merchant_by_item:
            for k, val in merchant_by_item[item_no].items():
                merged.setdefault(k, val)
        if item_no == winner.get("itemNumber"):
            for k, val in winner.items():
                merged.setdefault(k, val)
        enriched_variants.append(merged)
    variants = enriched_variants

    if not variants:
        offers = ld_schema.get("offers") or {}
        variants = [{"value": "", "barcode": ld_schema.get("sku"), "inStock": True, "price": offers.get("price")}]

    related = ld_schema.get("isRelatedTo") or []
    if isinstance(related, str):
        related_urls = [related]
    elif isinstance(related, list):
        related_urls = [str(x) for x in related if isinstance(x, str) and x]
    else:
        related_urls = []

    parsed = ParsedProduct(
        url=url or ld_schema.get("@id", ""),
        product_id=str(product.get("id") or ld_schema.get("sku") or ld_schema.get("productGroupID") or ""),
        product_group_id=str(product.get("productGroupId") or ld_schema.get("productGroupID") or ""),
        product_code=str(product.get("productCode") or ld_schema.get("sku") or ""),
        name=str(raw_name).strip(),
        title=title,
        brand=str(brand).strip(),
        category_id=str(safe_get(product, ["category", "id"], "")),
        category_name=str(safe_get(product, ["category", "name"], "")),
        gender=str(safe_get(product, ["gender", "name"], "")),
        color=str(color).strip(),
        web_color=str(web_color).strip(),
        tax=product.get("tax"),
        currency="TRY",
        images=images,
        attributes=attrs,
        variants=variants,
        merchant=safe_get(merchant_listing, ["merchant"], {}) or {},
        schema_description=str(ld_schema.get("description") or ""),
        related_urls=related_urls,
    )
    parsed.embedded_color_products = ld_hasvariant_to_products(parsed, ld_schema)
    return parsed


# -----------------------------------------------------------------------------
# Renk sayfalarını keşfetme ve renk x beden satırlarını oluşturma
# -----------------------------------------------------------------------------
def infer_model_candidate(product: ParsedProduct) -> Tuple[str, str]:
    """Model kodu adayı ve kaynak bilgisini döndürür.

    Kaynak `title` ise güvenilir kabul edilir. `product_code` ise sadece öneridir;
    çünkü Trendyol ürün kodu bazen gerçek model değil, platform içi/gruplama kodu olabilir.
    """
    text = f"{product.title} {product.name}"
    for token in slug_tokens(text):
        if is_likely_model_token(token):
            return clean_code(token), "title"

    product_code = product.product_code or ""
    m = re.search(r"[A-Za-zÇĞİÖŞÜçğıöşü]{2,}[A-Za-zÇĞİÖŞÜçğıöşü0-9]*\d+[A-Za-zÇĞİÖŞÜçğıöşü0-9]*", product_code)
    if m:
        candidate = clean_code(m.group(0))
        if is_likely_model_token(candidate):
            return candidate, "product_code"

    return "", ""


def infer_model_base(product: ParsedProduct) -> str:
    """Geriye dönük uyumluluk için model adayı döndürür; bulamazsa boş döner."""
    candidate, _source = infer_model_candidate(product)
    return candidate


def ask_model_base(product: ParsedProduct, config: ProgramConfig) -> str:
    candidate, source = infer_model_candidate(product)
    if source == "title":
        print(f"Ürün adından model kodu bulundu: {candidate}")
        return candidate

    if candidate:
        print("Ürün adında net model kodu bulunamadı.")
        print(f"Trendyol ürün kodundan öneri: {candidate}")
        raw = ask_text(
            "Bu modeli kullanmak için Enter'a basın veya gerçek model kodunu yazın",
            default=candidate,
            required=True,
        )
        return normalize_model_base_input(raw, product, config)

    raw = ask_text(
        "Ürün adında model kodu bulunamadı. Model kodunu yazın (örn: ersk100, 4700, br114)",
        required=True,
    )
    return normalize_model_base_input(raw, product, config)


def same_brand_in_url(seed: ParsedProduct, candidate_url: str) -> bool:
    if not seed.brand:
        return True
    path_parts = [p for p in urlparse(candidate_url).path.split("/") if p]
    if not path_parts:
        return True
    brand_slug = compact_key(path_parts[0])
    return compact_key(seed.brand) == brand_slug


def looks_like_same_product_url(seed: ParsedProduct, candidate_url: str) -> bool:
    """JSON-LD isRelatedTo içindeki benzer ürünlerden aynı model/renk linklerini ayıklar."""
    if not candidate_url:
        return False
    if not same_brand_in_url(seed, candidate_url):
        return False

    path = urlparse(candidate_url).path
    slug = path.rsplit("-p-", 1)[0]
    url_tokens = set(slug_tokens(slug))
    seed_tokens = set(slug_tokens(seed.title or seed.name))
    if not seed_tokens or not url_tokens:
        return False

    # İlgili ürün önerileri çok gürültülü olabilir.
    # Sadece ürün adında gerçekten görünen model kodu varsa related URL'leri renk sayfası kabul et.
    # Çorap gibi model kodu olmayan ürünlerde token benzerliği 36-40 gibi başka beden/grup
    # sayfalarını yanlışlıkla aynı ürün sanabilir.
    model_base, model_source = infer_model_candidate(seed)
    if model_source == "title" and model_base and model_base in url_tokens:
        return True

    return False


def absolute_url(seed_url: str, candidate: str) -> str:
    return urljoin(seed_url or "https://www.trendyol.com", candidate)


def collect_products_from_local_folder(seed: ParsedProduct, seed_html_file: str, config: ProgramConfig) -> List[ParsedProduct]:
    """Test amaçlı: kayıtlı HTML dosyası verilirse aynı klasördeki aynı modele ait HTML'leri de okur."""
    folder = Path(seed_html_file).expanduser().resolve().parent
    products = [seed]
    seen = {seed.product_id or seed.url or seed.title}
    candidates = list(folder.glob("*.html")) + list(folder.glob("*.html.txt")) + list(folder.glob("*.txt"))

    for file_path in candidates:
        if file_path.resolve() == Path(seed_html_file).expanduser().resolve():
            continue
        try:
            html_text = file_path.read_text(encoding="utf-8", errors="ignore")
            candidate = parse_trendyol_product(html_text, url="", only_merchant_variants=config.only_merchant_variants)
        except Exception:
            continue

        candidate_id = candidate.product_id or candidate.url or candidate.title
        if candidate_id in seen:
            continue
        # URL yoksa isim üzerinden kontrol et.
        name_score = token_overlap_score(seed.title, candidate.title)
        same_model = False
        model_base = infer_model_base(seed)
        if model_base and model_base in set(slug_tokens(candidate.title)):
            same_model = True
        if compact_key(seed.brand) == compact_key(candidate.brand) and (same_model or name_score >= 0.70):
            products.append(candidate)
            seen.add(candidate_id)

    return products


def token_overlap_score(a: str, b: str) -> float:
    a_tokens = set(slug_tokens(a))
    b_tokens = set(slug_tokens(b))
    if not a_tokens or not b_tokens:
        return 0.0
    return len(a_tokens & b_tokens) / max(len(a_tokens), 1)


def collect_color_products(seed_product: ParsedProduct, seed_html_text: str, config: ProgramConfig) -> Tuple[List[ParsedProduct], List[str]]:
    """V7 davranışı: diğer renkleri otomatik keşfetmez.

    Eski sürümlerde program JSON-LD `hasVariant`, `isRelatedTo` veya benzer linklerden
    başka renk sayfalarını bulmaya çalışıyordu. Trendyol bazı sayfalarda bu alanlara
    benzer ürünleri de koyduğu için sayfada olmayan beden/renk ekleme riski oluşabiliyordu.

    Yeni mantıkta her URL, yalnızca kendi sayfasındaki tek renk + o renkte gerçekten bulunan
    bedenler + o sayfanın görselleri olarak işlenir. Diğer renkler eklenmek isteniyorsa
    kullanıcı .txt dosyasına her renk URL'sini ayrı satır olarak yazar.
    """
    return [seed_product], []


def dedupe_products(products: List[ParsedProduct]) -> List[ParsedProduct]:
    out: List[ParsedProduct] = []
    seen_ids = set()
    seen_color_title = set()
    for p in products:
        key_id = p.product_id or p.url
        key_color_title = (compact_key(p.brand), compact_key(p.color or p.web_color), compact_key(p.title))
        if key_id and key_id in seen_ids:
            continue
        if key_color_title in seen_color_title:
            continue
        out.append(p)
        if key_id:
            seen_ids.add(key_id)
        seen_color_title.add(key_color_title)
    return out


def size_for_variant(variant: Dict[str, Any]) -> str:
    return str(
        variant.get("value")
        or variant.get("beautifiedValue")
        or safe_get(variant, ["variantAttributes", 0, "attributeValue"], "")
        or ""
    ).strip()


def barcode_for_variant(product: ParsedProduct, variant: Dict[str, Any]) -> str:
    barcode = variant.get("barcode") or variant.get("barcodeNo")
    if barcode:
        return str(barcode).strip()
    # JSON-LD hasVariant içindeki sku/itemNumber Trendyol içerik id'sidir; gerçek barkod değildir.
    # Bu durumda Barkod kolonu stok kodu mantığıyla üretilen benzersiz koda düşer.
    if variant.get("_source") == "json_ld_hasVariant":
        return ""
    item_number = variant.get("itemNumber")
    return str(item_number).strip() if item_number else ""


def filter_product_variants(product: ParsedProduct, config: ProgramConfig) -> List[Dict[str, Any]]:
    variants = [v for v in product.variants if isinstance(v, dict)]
    if not config.include_out_of_stock:
        in_stock = [v for v in variants if v.get("inStock", True)]
        variants = in_stock or variants

    seen = set()
    unique = []
    for v in variants:
        key = v.get("itemNumber") or v.get("barcode") or size_for_variant(v)
        if key in seen:
            continue
        seen.add(key)
        unique.append(v)
    return unique


def sort_sizes(sizes: Iterable[str]) -> List[str]:
    def key_func(size: str):
        s = str(size).upper().replace(" ", "")
        # 75B, 80C gibi sütyen bedenleri için önce sayı sonra harf.
        m = re.match(r"^(\d+)([A-ZÇĞİÖŞÜ]*)$", s)
        if m:
            return (0, int(m.group(1)), m.group(2))
        # S-M-L-XL sıralaması.
        order = {"XS": 1, "S": 2, "M": 3, "L": 4, "XL": 5, "XXL": 6, "2XL": 6, "3XL": 7, "4XL": 8}
        if s in order:
            return (1, order[s], s)
        # 40-44 gibi aralıklı numaralar.
        m = re.match(r"^(\d+)[-–](\d+)$", s)
        if m:
            return (2, int(m.group(1)), int(m.group(2)))
        return (9, s)

    return sorted({str(x).strip() for x in sizes if str(x).strip()}, key=key_func)


def build_rows_for_all_colors(products: List[ParsedProduct], config: ProgramConfig) -> Tuple[List[Tuple[ParsedProduct, Dict[str, Any]]], List[str]]:
    """Her renk için yalnızca o renk sayfasında gerçekten bulunan beden satırlarını üretir.

    Önceki sürümlerde isteğe bağlı olarak "diğer renklerde görülen bedeni bu renge de ekle"
    mantığı vardı. Bu özellik kaldırıldı. Böylece sayfada/renkte bulunmayan 36-40 gibi
    bedenler otomatik olarak tabloya eklenmez.
    """
    warnings: List[str] = []
    rows: List[Tuple[ParsedProduct, Dict[str, Any]]] = []

    for p in products:
        variants = filter_product_variants(p, config)
        sizes_to_write = [size_for_variant(v) for v in variants]

        if not sizes_to_write:
            rows.append((p, {"value": "", "inStock": True}))
            continue

        for variant in variants:
            rows.append((p, variant))

    return rows, warnings

# -----------------------------------------------------------------------------
# Excel okuma/yazma
# -----------------------------------------------------------------------------
def find_sheet(wb, aliases: List[str]) -> Worksheet:
    wanted = {compact_key(x) for x in aliases}
    for ws in wb.worksheets:
        if compact_key(ws.title) in wanted:
            return ws
    for ws in wb.worksheets:
        key = compact_key(ws.title)
        if "urunlerinizi" in key and "listeleyin" in key:
            return ws
    raise RuntimeError(f"Hedef sheet bulunamadı. Aranan adlar: {', '.join(aliases)}")


def find_lookup_sheet(wb) -> Optional[Worksheet]:
    wanted = {compact_key(x) for x in LOOKUP_SHEET_ALIASES}
    for ws in wb.worksheets:
        if compact_key(ws.title) in wanted:
            return ws
    return None


def find_header_row(ws: Worksheet) -> int:
    for row in range(1, min(ws.max_row, 25) + 1):
        vals = [compact_key(ws.cell(row, col).value) for col in range(1, ws.max_column + 1)]
        if compact_key("Barkod") in vals and compact_key("Ürün Adı") in vals:
            return row
    raise RuntimeError(f"'{ws.title}' içinde başlık satırı bulunamadı.")


def get_headers(ws: Worksheet, header_row: int) -> Dict[str, int]:
    headers: Dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(header_row, col).value
        if value is not None and str(value).strip():
            headers[str(value).strip()] = col
    return headers


def get_first_data_row(ws: Worksheet, header_row: int, headers: Dict[str, int]) -> int:
    marker_cols = []
    for name in ["Barkod", "Ürün Adı", "Stok Kodu"]:
        if name in headers:
            marker_cols.append(headers[name])
    start = header_row + 1
    for row in range(start, max(ws.max_row + 2, start + 1)):
        if not any(ws.cell(row, col).value for col in marker_cols):
            return row
    return ws.max_row + 1


def copy_row_style(ws: Worksheet, source_row: int, target_row: int) -> None:
    if source_row == target_row:
        return
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for col in range(1, ws.max_column + 1):
        src = ws.cell(source_row, col)
        dst = ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.protection:
            dst.protection = copy(src.protection)
        if src.comment:
            dst.comment = copy(src.comment)


def build_validation_maps(lookup_ws: Optional[Worksheet]) -> Dict[str, Dict[str, Any]]:
    if lookup_ws is None:
        return {}
    maps: Dict[str, Dict[str, Any]] = {}
    for col in range(1, lookup_ws.max_column + 1):
        header = lookup_ws.cell(1, col).value
        if not header:
            continue
        values: Dict[str, Any] = {}
        for row in range(2, lookup_ws.max_row + 1):
            val = lookup_ws.cell(row, col).value
            if val is None or str(val).strip() == "":
                continue
            values[normalize_text(val)] = val
        maps[compact_key(header)] = values
    return maps


def best_fuzzy_match(value: Any, allowed: Dict[str, Any], cutoff: float = 0.92) -> Optional[Any]:
    key = normalize_text(value)
    if not key or not allowed:
        return None
    match = difflib.get_close_matches(key, list(allowed.keys()), n=1, cutoff=cutoff)
    return allowed[match[0]] if match else None


def validate_value(header: str, value: Any, allowed_maps: Dict[str, Dict[str, Any]], fuzzy: bool = False) -> ValidationResult:
    if value is None or value == "":
        return ValidationResult("")
    allowed = allowed_maps.get(compact_key(header))
    if not allowed:
        return ValidationResult(value)
    key = normalize_text(value)
    if key in allowed:
        return ValidationResult(allowed[key])
    if fuzzy:
        candidate = best_fuzzy_match(value, allowed)
        if candidate is not None:
            return ValidationResult(candidate, f"'{header}' için '{value}' yerine yakın eşleşme '{candidate}' yazıldı.")
    return ValidationResult("", f"'{header}' için '{value}' değeri Excel seçeneklerinde bulunamadı; hücre boş bırakıldı.")


def get_template_default(ws: Worksheet, header_row: int, headers: Dict[str, int], header_name: str) -> Any:
    col = headers.get(header_name)
    if not col:
        return None
    return ws.cell(header_row + 1, col).value


def is_program_controlled_header(header: str) -> bool:
    """GUI'de elle doldurma alanı olarak göstermeyeceğimiz kolonları belirler."""
    ck = compact_key(header)
    exact_names = [
        "Barkod",
        "Model Kodu",
        "Marka",
        "Kategori",
        "Para Birimi",
        "Ürün Adı",
        "Ürün Açıklaması",
        "Ürün Stok Adedi",
        "Stok Kodu",
        "KDV Oranı",
        "ÖTV Oranı",
        "Desi",
        "Sevkiyat Süresi",
        "Sevkiyat Tipi",
        "Beden",
        "Renk",
        "Web Color",
        "Cinsiyet",
    ]
    if ck in {compact_key(x) for x in exact_names}:
        return True
    if "piyasasatisfiyati" in ck or "trendyoldasatilacakfiyat" in ck:
        return True
    if re.match(r"gorsel\d+$", ck):
        return True
    return False


def candidate_manual_headers(headers: Dict[str, int]) -> List[str]:
    """Excel'de elle doldurulabilecek ek kolonları başlık sırasıyla döndürür."""
    return [header for header, _col in sorted(headers.items(), key=lambda item: item[1]) if not is_program_controlled_header(header)]


def load_template_manual_fields(xlsx_path: str) -> Tuple[List[str], Dict[str, List[Any]], Dict[str, Any]]:
    """GUI için Excel başlıklarını, dropdown seçeneklerini ve şablon varsayılanlarını okur."""
    wb = load_workbook(str(Path(xlsx_path).expanduser()), data_only=True)
    ws = find_sheet(wb, TARGET_SHEET_ALIASES)
    lookup_ws = find_lookup_sheet(wb)
    allowed_maps = build_validation_maps(lookup_ws)
    header_row = find_header_row(ws)
    headers = get_headers(ws, header_row)
    manual_headers = candidate_manual_headers(headers)

    choices: Dict[str, List[Any]] = {}
    defaults: Dict[str, Any] = {}
    for header in manual_headers:
        allowed = allowed_maps.get(compact_key(header), {})
        if allowed:
            # Aynı görünen değerleri koruyarak listele.
            seen = set()
            vals = []
            for val in allowed.values():
                key = str(val)
                if key in seen:
                    continue
                seen.add(key)
                vals.append(val)
            choices[header] = vals
        default = get_template_default(ws, header_row, headers, header)
        if default is not None:
            defaults[header] = default
    wb.close()
    return manual_headers, choices, defaults


def map_gender(product: ParsedProduct, allowed_maps: Dict[str, Dict[str, Any]]) -> str:
    allowed = allowed_maps.get(compact_key("Cinsiyet"), {})
    name_key = compact_key(product.title or product.name)
    candidates: List[str] = []
    if "erkek" in name_key:
        candidates.extend(["Erkek", "Unisex"])
    if "kadin" in name_key or "kiz" in name_key:
        candidates.extend(["Kadın / Kız", "Kadın", "Unisex"])
    if product.gender:
        if compact_key(product.gender) == "kadin":
            candidates.extend(["Kadın / Kız", "Kadın"])
        elif compact_key(product.gender) == "erkek":
            candidates.append("Erkek")
        else:
            candidates.append(product.gender)
    candidates.append("Unisex")

    for candidate in candidates:
        key = normalize_text(candidate)
        if not allowed or key in allowed:
            return allowed.get(key, candidate)
    return candidates[0] if candidates else ""


def build_description(product: ParsedProduct) -> str:
    desc = product.schema_description.strip()
    if desc and "yorumlarini inceleyin" not in normalize_text(desc):
        return desc

    highlights = []
    for key in [
        "Materyal",
        "Materyal Bileşeni",
        "Kalıp",
        "Kap",
        "Tip",
        "Paket İçeriği",
        "Desen",
        "Renk",
        "Kumaş Tipi",
        "Dokuma Tipi",
        "Ek Özellik",
        "Ortam",
        "Sezon",
    ]:
        value = product.attributes.get(key)
        if value:
            highlights.append(f"{key}: {value}")
    feature_text = "; ".join(highlights[:10])
    category = product.category_name or "ürün"
    if feature_text:
        return f"{product.title}, {category} kategorisinde listelenen bir üründür. Öne çıkan ürün bilgileri: {feature_text}."
    return f"{product.title}, {category} kategorisinde listelenen bir üründür."


def model_code(config: ProgramConfig, product: ParsedProduct) -> str:
    """Model kodu formatı: dv + marka + model_gövdesi."""
    prefix = clean_code(config.model_prefix)
    brand = clean_code(product.brand)
    base = clean_code(product.model_base or config.master_model_code or infer_model_base(product))

    # Kullanıcı model alanına yanlışlıkla prefix/marka yazdıysa tekrar etmesin.
    if prefix and base.startswith(prefix):
        base = base[len(prefix):]
    if brand and base.startswith(brand):
        base = base[len(brand):]

    return f"{prefix}{brand}{base}"


def stock_code_for_variant(product: ParsedProduct, variant: Dict[str, Any], config: ProgramConfig) -> str:
    """Stok kodu ve barkod formatı: dv + marka + model + renk kısaltması + beden."""
    model = model_code(config, product)
    clr = color_abbrev(product.color or product.web_color)
    size = clean_code(size_for_variant(variant))
    return f"{model}{clr}{size}"


def value_for_header(
    header: str,
    product: ParsedProduct,
    variant: Dict[str, Any],
    ws: Worksheet,
    header_row: int,
    headers: Dict[str, int],
    allowed_maps: Dict[str, Dict[str, Any]],
    config: ProgramConfig,
) -> Any:
    ck = compact_key(header)
    selling_price, original_price = parse_price(variant.get("price"))

    if ck == compact_key("Barkod"):
        # Kullanıcı isteği: Barkod, Stok Kodu ile aynı üretilsin.
        return stock_code_for_variant(product, variant, config)
    if ck == compact_key("Model Kodu"):
        return model_code(config, product)
    if ck == compact_key("Marka"):
        return product.brand
    if ck == compact_key("Kategori"):
        return get_template_default(ws, header_row, headers, "Kategori") or product.category_id
    if ck == compact_key("Para Birimi"):
        return get_template_default(ws, header_row, headers, "Para Birimi") or product.currency or "TRY"
    if ck == compact_key("Ürün Adı"):
        return product.title
    if ck == compact_key("Ürün Açıklaması"):
        return build_description(product)
    if "piyasasatisfiyati" in ck:
        return original_price if original_price is not None else selling_price
    if "trendyoldasatilacakfiyat" in ck:
        return selling_price
    if ck == compact_key("Ürün Stok Adedi"):
        return config.stock
    if ck == compact_key("Stok Kodu"):
        return stock_code_for_variant(product, variant, config)
    if ck == compact_key("KDV Oranı"):
        return product.tax if product.tax is not None else get_template_default(ws, header_row, headers, "KDV Oranı")
    if ck == compact_key("ÖTV Oranı"):
        return config.otv
    if ck == compact_key("Desi"):
        return config.desi
    if ck == compact_key("Sevkiyat Süresi"):
        return config.sevkiyat_suresi
    if ck == compact_key("Sevkiyat Tipi"):
        return config.sevkiyat_tipi if config.sevkiyat_tipi else get_template_default(ws, header_row, headers, "Sevkiyat Tipi")
    if ck == compact_key("Beden"):
        return size_for_variant(variant)
    if ck == compact_key("Renk"):
        return product.color or product.web_color
    if ck == compact_key("Web Color"):
        return product.web_color or product.color
    if ck == compact_key("Cinsiyet"):
        return product.attributes.get("Cinsiyet") or map_gender(product, allowed_maps)

    img_match = re.match(r"gorsel(\d+)$", ck)
    if img_match:
        idx = int(img_match.group(1)) - 1
        return product.images[idx] if 0 <= idx < len(product.images) else ""

    if config.fill_producer_from_merchant:
        if ck == compact_key("Üretici Adı"):
            return product.merchant.get("officialName") or product.merchant.get("name") or ""
        if ck == compact_key("Üretici Mail Adresi"):
            return product.merchant.get("registeredEmailAddress") or ""
        if ck == compact_key("Üretici Adres Bilgisi"):
            return product.merchant.get("address") or ""

    attr_by_key = {compact_key(k): v for k, v in product.attributes.items()}
    value = attr_by_key.get(ck, "")
    if (value is None or value == "") and config.manual_field_values:
        value = config.manual_field_values.get(header, "")
    return value


def normalize_output_path(out_path: str, xlsx_path: str) -> str:
    """Çıktı yolu klasörse veya .xlsx uzantısızsa güvenli dosya yoluna çevirir."""
    template = Path(xlsx_path).expanduser()
    raw = str(out_path or "").strip().strip('"').strip("'")
    path = Path(raw).expanduser() if raw else template.with_name(f"{template.stem}_dolu.xlsx")

    if path.exists() and path.is_dir():
        path = path / f"{template.stem}_dolu.xlsx"
    elif path.suffix.lower() != ".xlsx":
        # Kullanıcı dosya adı yazdı ama uzantı eklemediyse otomatik tamamla.
        path = path.with_suffix(".xlsx")

    return str(path)


def save_workbook_safely(wb, out_path: str) -> None:
    try:
        wb.save(out_path)
    except PermissionError as exc:
        raise RuntimeError(
            "Excel kaydedilemedi. Çıktı dosyası Excel'de açık olabilir veya yazma izniniz olmayabilir; "
            "dosya Excel'de açıksa kapatın veya farklı bir çıktı adı verin. "
            f"Problemli yol: {out_path}"
        ) from exc


def fill_workbook(rows: List[Tuple[ParsedProduct, Dict[str, Any]]], config: ProgramConfig) -> Tuple[int, List[str]]:
    wb = load_workbook(config.xlsx_path)
    ws = find_sheet(wb, TARGET_SHEET_ALIASES)
    lookup_ws = find_lookup_sheet(wb)
    allowed_maps = build_validation_maps(lookup_ws)
    header_row = find_header_row(ws)
    headers = get_headers(ws, header_row)
    warnings: List[str] = []

    start_row = get_first_data_row(ws, header_row, headers)
    template_row = header_row + 1

    for offset, (product, variant) in enumerate(rows):
        row = start_row + offset
        copy_row_style(ws, template_row, row)
        for header, col in headers.items():
            value = value_for_header(header, product, variant, ws, header_row, headers, allowed_maps, config)
            validated = validate_value(header, value, allowed_maps, fuzzy=config.fuzzy_validation)
            if validated.warning:
                warnings.append(f"Satır {row}: {validated.warning}")
            ws.cell(row, col).value = validated.value

    save_workbook_safely(wb, config.out_path)
    return len(rows), warnings


# -----------------------------------------------------------------------------
# Kullanıcıdan bilgi alma
# -----------------------------------------------------------------------------
def ask_text(prompt: str, default: str = "", required: bool = False) -> str:
    while True:
        suffix = f" [{default}]" if default else ""
        value = input(f"{prompt}{suffix}: ").strip()
        if not value and default:
            value = default
        if value or not required:
            return value
        print("Bu alan zorunlu, lütfen değer girin.")


def ask_int(prompt: str, default: Optional[int] = None, required: bool = False) -> int:
    while True:
        suffix = f" [{default}]" if default is not None else ""
        raw = input(f"{prompt}{suffix}: ").strip()
        if not raw and default is not None:
            return int(default)
        if not raw and not required:
            return 0
        try:
            return int(raw)
        except ValueError:
            print("Lütfen tam sayı girin. Örnek: 2")


def ask_float_or_text(prompt: str, default: Any) -> Any:
    raw = input(f"{prompt} [{default}]: ").strip()
    if not raw:
        return default
    try:
        return float(raw.replace(",", "."))
    except ValueError:
        return raw


def ask_yes_no(prompt: str, default: bool = True) -> bool:
    default_text = "E" if default else "H"
    while True:
        raw = input(f"{prompt} (E/H) [{default_text}]: ").strip().lower()
        if not raw:
            return default
        if raw in {"e", "evet", "y", "yes"}:
            return True
        if raw in {"h", "hayır", "hayir", "n", "no"}:
            return False
        print("Lütfen E veya H girin.")


def ask_source_urls() -> Tuple[str, List[str]]:
    """Kullanıcıdan tek URL mi, yoksa URL listesi içeren .txt mi kullanılacağını alır."""
    while True:
        choice = input("Ürünleri nasıl girmek istiyorsunuz? Tek URL için 1, her renk URL'si ayrı satır olan .txt için 2 [1]: ").strip().lower()
        if not choice:
            choice = "1"
        if choice in {"1", "url", "u", "tek", "tek url"}:
            url = ask_text("Trendyol ürün URL'si", required=True)
            return "url", [url]
        if choice in {"2", "txt", ".txt", "dosya", "liste"}:
            txt_path = ask_text("Her renk/ürün URL'si ayrı satır olan .txt dosya yolu", required=True)
            while not Path(txt_path).expanduser().exists():
                print(f"TXT dosyası bulunamadı: {txt_path}")
                txt_path = ask_text("Her renk/ürün URL'si ayrı satır olan .txt dosya yolu", required=True)
            urls = read_urls_from_txt(txt_path)
            if not urls:
                print("TXT dosyasında okunabilir URL bulunamadı. Her satıra bir Trendyol ürün URL'si yazın.")
                continue
            print(f"TXT dosyasından {len(urls)} URL okundu. Her URL kendi rengi olarak işlenecek; diğer renkler otomatik aranmayacak.")
            return "txt", urls
        print("Lütfen 1 veya 2 girin. 1=Tek URL, 2=.txt URL listesi")


def canonical_product_key(url: str) -> str:
    """Aynı ürünün farklı query parametreli URL'lerini tekilleştirmek için anahtar üretir."""
    pid = product_id_from_url(url)
    if pid:
        return pid
    return url.split("?", 1)[0].rstrip("/")


def read_urls_from_txt(txt_path: str) -> List[str]:
    """
    Alt alta yazılmış Trendyol URL'lerini okur.

    V6 düzeltmesi:
    - Bir satırda virgül ile yanlışlıkla iki URL yapışmışsa ikisini ayrı okur.
    - /pd/... gibi göreli Trendyol linklerini https://www.trendyol.com ile tamamlar.
    - Aynı ürün id'si farklı query parametreleriyle tekrar geldiyse tekilleştirir.
    """
    path = Path(txt_path).expanduser()
    lines = path.read_text(encoding="utf-8", errors="ignore").splitlines()
    urls: List[str] = []
    seen = set()

    # Boşluk veya virgülde biter; böylece "...?sav=true,/pd/..." gibi yapışık URL'ler ayrılır.
    url_pattern = re.compile(
        r"https?://[^\s,]+|www\.trendyol\.com/[^\s,]+|trendyol\.com/[^\s,]+|/(?:pd/)?[^\s,]*?-p-\d+[^\s,]*",
        flags=re.I,
    )

    for line_no, line in enumerate(lines, start=1):
        raw_line = line.strip().strip('"').strip("'")
        if not raw_line or raw_line.startswith("#"):
            continue

        matches = [m.group(0).strip().rstrip(";)]\"'") for m in url_pattern.finditer(raw_line)]
        if not matches:
            print(f"UYARI: TXT satır {line_no} içinde URL bulunamadı: {raw_line[:120]}")
            continue

        for raw in matches:
            if raw.startswith("www."):
                raw = "https://" + raw
            elif raw.startswith("trendyol.com"):
                raw = "https://www." + raw
            elif raw.startswith("/"):
                raw = "https://www.trendyol.com" + raw

            key = canonical_product_key(raw)
            if raw and key not in seen:
                urls.append(raw)
                seen.add(key)

    return urls


def build_config_interactively() -> ProgramConfig:
    print("\nTrendyol URL -> Excel ürün ekleme programı")
    print("Gerekli bilgiler sırayla istenecek. Dosya yollarında tırnak kullanmanıza gerek yok.\n")

    source_mode, urls = ask_source_urls()
    first_url = urls[0]

    xlsx_path = ask_text("Doldurulacak .xlsx dosya yolu", required=True)
    while not Path(xlsx_path).expanduser().exists():
        print(f"Excel dosyası bulunamadı: {xlsx_path}")
        xlsx_path = ask_text("Doldurulacak .xlsx dosya yolu", required=True)

    sevkiyat_suresi = ask_int("Sevkiyat süresi kaç gün olsun?", required=True)

    default_out = str(Path(xlsx_path).expanduser().with_name(f"{Path(xlsx_path).stem}_dolu{Path(xlsx_path).suffix}"))
    out_path = ask_text("Çıktı .xlsx dosya yolu veya çıktı klasörü", default=default_out)
    out_path = normalize_output_path(out_path, xlsx_path)
    print(f"Çıktı dosyası olarak kullanılacak yol: {out_path}")

    print("\nOpsiyonel ayarlar")
    model_prefix = ask_text("Model kodu prefix", default=DEFAULT_MODEL_PREFIX)
    stock = ask_int("Her satır için stok adedi", default=DEFAULT_STOCK)
    desi = ask_float_or_text("Desi", default=DEFAULT_DESI)
    otv = ask_float_or_text("ÖTV oranı", default=DEFAULT_OTV)
    # V7: Diğer renkler otomatik aranmaz. Her renk için URL .txt dosyasına ayrı satır olarak eklenmelidir.
    fetch_all_colors = False
    include_out_of_stock = ask_yes_no("Stok dışı bedenler de eklensin mi?", DEFAULT_INCLUDE_OUT_OF_STOCK)

    # Kullanıcı isteği: renkler arasında beden yayma özelliği tamamen kaldırıldı.
    add_missing_size_rows = False

    fuzzy_validation = ask_yes_no("Excel seçeneklerinde yakın eşleşme varsa otomatik kullanılsın mı?", False)

    return ProgramConfig(
        url=first_url,
        xlsx_path=str(Path(xlsx_path).expanduser()),
        out_path=str(Path(out_path).expanduser()),
        sevkiyat_suresi=sevkiyat_suresi,
        html_file="",
        model_prefix=model_prefix,
        stock=stock,
        desi=desi,
        otv=otv,
        fetch_all_colors=fetch_all_colors,
        include_out_of_stock=include_out_of_stock,
        add_missing_size_rows=add_missing_size_rows,
        fuzzy_validation=fuzzy_validation,
        source_mode=source_mode,
        urls=urls,
    )

# -----------------------------------------------------------------------------
# Ana çalışma akışı
# -----------------------------------------------------------------------------
def read_seed_html(config: ProgramConfig) -> str:
    if config.html_file:
        return Path(config.html_file).read_text(encoding="utf-8", errors="ignore")
    return fetch_html(config.url)


def model_cache_key(product: ParsedProduct) -> str:
    """Aynı ürünün farklı renk URL'lerinde model kodunu tekrar sormamak için anahtar üretir."""
    for value in [product.product_code, product.product_group_id]:
        key = compact_key(value)
        if key:
            return key

    # Son çare: renk ve beden kelimelerini temizlenmiş ürün başlığından yaklaşık anahtar üret.
    tokens = []
    size_like = re.compile(r"^\d{2,3}(?:[-–]\d{2,3})?$|^\d{2,3}[a-z]{1,2}$", re.I)
    for token in slug_tokens(product.title or product.name):
        if token in {compact_key(x) for x in COLOR_WORDS}:
            continue
        if size_like.fullmatch(token):
            continue
        tokens.append(token)
    return compact_key(product.brand) + "_" + "_".join(tokens[:8])


def process_one_url(
    url: str,
    base_config: ProgramConfig,
    index: int,
    total: int,
    model_cache: Optional[Dict[str, str]] = None,
) -> Tuple[List[Tuple[ParsedProduct, Dict[str, Any]]], List[str]]:
    """Tek URL'i okuyup Excel'e yazılacak satırları üretir.

    V7: URL, tek renk sayfası kabul edilir. JSON-LD hasVariant/isRelatedTo üzerinden
    diğer renkler otomatik eklenmez. Kullanıcı her renk URL'sini .txt dosyasına ayrı
    satır olarak yazmalıdır.
    """
    config = copy(base_config)
    config.url = url
    config.master_model_code = ""
    config.fetch_all_colors = False

    print(f"\nÜrün sayfası okunuyor ({index}/{total})...")
    print(f"URL: {url}")
    seed_html = read_seed_html(config)
    seed_product = parse_trendyol_product(seed_html, url=config.url, only_merchant_variants=config.only_merchant_variants)

    print(f"Ürün bulundu: {seed_product.title}")
    print(f"Sayfadaki renk: {seed_product.color or seed_product.web_color or '-'}")

    cache_key = model_cache_key(seed_product)
    if model_cache is not None and cache_key in model_cache:
        model_base = model_cache[cache_key]
        print(f"Bu ürün/model için daha önce girilen model kodu kullanılacak: {model_base}")
    else:
        if config.model_resolver:
            model_base = config.model_resolver(seed_product, config)
        else:
            model_base = ask_model_base(seed_product, config)
        if model_cache is not None and cache_key:
            model_cache[cache_key] = model_base

    seed_product.model_base = model_base
    config.master_model_code = model_base
    print(f"Model kodu: {model_code(config, seed_product)}")

    # V7: Sadece bu URL'nin ürününü işle. Diğer renkleri otomatik toplama yok.
    products = [seed_product]
    rows, row_warnings = build_rows_for_all_colors(products, config)
    print(f"Bu URL için Excel'e yazılacak satır sayısı: {len(rows)}")
    return rows, row_warnings


def main() -> None:
    config = build_config_interactively()

    all_rows: List[Tuple[ParsedProduct, Dict[str, Any]]] = []
    all_warnings: List[str] = []
    total = len(config.urls) if config.urls else 1
    model_cache: Dict[str, str] = {}

    for idx, url in enumerate(config.urls or [config.url], start=1):
        try:
            rows, warnings = process_one_url(url, config, idx, total, model_cache)
            all_rows.extend(rows)
            all_warnings.extend(warnings)
        except Exception as exc:
            message = f"URL işlenemedi ({url}): {exc}"
            all_warnings.append(message)
            print(f"UYARI: {message}")
            if total == 1:
                raise

    if not all_rows:
        raise RuntimeError("Excel'e yazılacak satır oluşturulamadı.")

    print(f"\nToplam Excel'e yazılacak satır sayısı: {len(all_rows)}")
    count, excel_warnings = fill_workbook(all_rows, config)

    print("\nTamamlandı.")
    print(f"Eklenen satır sayısı: {count}")
    print(f"Çıktı dosyası: {config.out_path}")

    all_warnings.extend(excel_warnings)
    if all_warnings:
        print("\nUyarılar:")
        for warning in all_warnings[:100]:
            print(f"- {warning}")
        if len(all_warnings) > 100:
            print(f"- ... {len(all_warnings) - 100} uyarı daha var")



# -----------------------------------------------------------------------------
# Tkinter GUI
# -----------------------------------------------------------------------------
class GuiTextRedirector:
    def __init__(self, widget):
        self.widget = widget

    def write(self, message: str) -> None:
        if not message:
            return
        self.widget.insert("end", message)
        self.widget.see("end")
        self.widget.update_idletasks()

    def flush(self) -> None:
        pass


def ask_model_base_gui(product: ParsedProduct, config: ProgramConfig, parent=None) -> str:
    """GUI içinde input() yerine küçük pencereyle model kodu sorar."""
    import tkinter as tk
    from tkinter import simpledialog

    candidate, source = infer_model_candidate(product)
    if source == "title":
        print(f"Ürün adından model kodu bulundu: {candidate}")
        return candidate

    if candidate:
        print("Ürün adında net model kodu bulunamadı.")
        print(f"Trendyol ürün kodundan öneri: {candidate}")
        prompt = (
            f"Ürün: {product.title}\n\n"
            f"Trendyol ürün kodundan önerilen model: {candidate}\n\n"
            "Bu modeli kullanmak için Tamam'a basın veya gerçek model kodunu yazın.\n"
            "Örnek: ersk100, 4700, br114"
        )
        raw = simpledialog.askstring(
            "Model Kodu Gerekli",
            prompt,
            initialvalue=candidate,
            parent=parent,
        )
        if raw is None:
            raise RuntimeError("Model kodu girişi iptal edildi.")
        raw = raw.strip() or candidate
        return normalize_model_base_input(raw, product, config)

    while True:
        prompt = (
            f"Ürün: {product.title}\n\n"
            "Ürün adında model kodu bulunamadı. Model kodunu yazın.\n"
            "Örnek: ersk100, 4700, br114"
        )
        raw = simpledialog.askstring("Model Kodu Gerekli", prompt, parent=parent)
        if raw is None:
            raise RuntimeError("Model kodu girişi iptal edildi.")
        raw = raw.strip()
        if raw:
            return normalize_model_base_input(raw, product, config)


class TrendyolExcelGui:
    def __init__(self, root):
        import tkinter as tk
        from tkinter import ttk

        self.tk = tk
        self.ttk = ttk
        self.root = root
        root.title("Trendyol URL → Excel Ürün Ekleme")
        root.geometry("980x760")
        root.minsize(850, 620)

        self.source_mode = tk.StringVar(value="url")
        self.url_var = tk.StringVar()
        self.txt_var = tk.StringVar()
        self.xlsx_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.shipping_var = tk.StringVar(value="2")
        self.prefix_var = tk.StringVar(value=DEFAULT_MODEL_PREFIX)
        self.stock_var = tk.StringVar(value=str(DEFAULT_STOCK))
        self.desi_var = tk.StringVar(value=str(DEFAULT_DESI))
        self.otv_var = tk.StringVar(value=str(DEFAULT_OTV))
        self.include_oos_var = tk.BooleanVar(value=DEFAULT_INCLUDE_OUT_OF_STOCK)
        self.fuzzy_var = tk.BooleanVar(value=False)
        self.manual_field_vars: Dict[str, Any] = {}
        self.manual_field_choices: Dict[str, List[Any]] = {}

        self._build_ui()
        self._toggle_source()

    def _build_ui(self) -> None:
        tk = self.tk
        ttk = self.ttk

        main = ttk.Frame(self.root, padding=12)
        main.pack(fill="both", expand=True)

        title = ttk.Label(main, text="Trendyol ürünlerini Excel şablonuna ekle", font=("Segoe UI", 14, "bold"))
        title.pack(anchor="w", pady=(0, 10))

        source_box = ttk.LabelFrame(main, text="1) Ürün Kaynağı", padding=10)
        source_box.pack(fill="x", pady=(0, 8))
        ttk.Radiobutton(source_box, text="Tek ürün URL'si", variable=self.source_mode, value="url", command=self._toggle_source).grid(row=0, column=0, sticky="w")
        ttk.Radiobutton(source_box, text="URL listesi .txt (her renk/ürün ayrı satır)", variable=self.source_mode, value="txt", command=self._toggle_source).grid(row=0, column=1, sticky="w", padx=(18, 0))

        self.url_row = ttk.Frame(source_box)
        self.url_row.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        source_box.columnconfigure(2, weight=1)
        self.url_row.columnconfigure(1, weight=1)
        ttk.Label(self.url_row, text="Trendyol URL:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(self.url_row, textvariable=self.url_var).grid(row=0, column=1, sticky="ew")

        self.txt_row = ttk.Frame(source_box)
        self.txt_row.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        self.txt_row.columnconfigure(1, weight=1)
        ttk.Label(self.txt_row, text="URL .txt dosyası:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(self.txt_row, textvariable=self.txt_var).grid(row=0, column=1, sticky="ew")
        ttk.Button(self.txt_row, text="Seç", command=self._browse_txt).grid(row=0, column=2, padx=(8, 0))

        file_box = ttk.LabelFrame(main, text="2) Excel Dosyaları", padding=10)
        file_box.pack(fill="x", pady=(0, 8))
        file_box.columnconfigure(1, weight=1)
        ttk.Label(file_box, text="Doldurulacak .xlsx:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=3)
        ttk.Entry(file_box, textvariable=self.xlsx_var).grid(row=0, column=1, sticky="ew", pady=3)
        ttk.Button(file_box, text="Seç", command=self._browse_xlsx).grid(row=0, column=2, padx=(8, 0), pady=3)

        ttk.Label(file_box, text="Çıktı .xlsx / klasör:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=3)
        ttk.Entry(file_box, textvariable=self.out_var).grid(row=1, column=1, sticky="ew", pady=3)
        out_buttons = ttk.Frame(file_box)
        out_buttons.grid(row=1, column=2, padx=(8, 0), pady=3)
        ttk.Button(out_buttons, text="Dosya", command=self._browse_out_file).pack(side="left")
        ttk.Button(out_buttons, text="Klasör", command=self._browse_out_dir).pack(side="left", padx=(4, 0))

        opt_box = ttk.LabelFrame(main, text="3) Ayarlar", padding=10)
        opt_box.pack(fill="x", pady=(0, 8))
        for i in range(8):
            opt_box.columnconfigure(i, weight=1)

        ttk.Label(opt_box, text="Sevkiyat süresi (gün):").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(opt_box, textvariable=self.shipping_var, width=10).grid(row=0, column=1, sticky="w", pady=3)
        ttk.Label(opt_box, text="Model prefix:").grid(row=0, column=2, sticky="w", pady=3)
        ttk.Entry(opt_box, textvariable=self.prefix_var, width=10).grid(row=0, column=3, sticky="w", pady=3)
        ttk.Label(opt_box, text="Stok:").grid(row=0, column=4, sticky="w", pady=3)
        ttk.Entry(opt_box, textvariable=self.stock_var, width=10).grid(row=0, column=5, sticky="w", pady=3)

        ttk.Label(opt_box, text="Desi:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(opt_box, textvariable=self.desi_var, width=10).grid(row=1, column=1, sticky="w", pady=3)
        ttk.Label(opt_box, text="ÖTV oranı:").grid(row=1, column=2, sticky="w", pady=3)
        ttk.Entry(opt_box, textvariable=self.otv_var, width=10).grid(row=1, column=3, sticky="w", pady=3)
        ttk.Checkbutton(opt_box, text="Stok dışı bedenleri de ekle", variable=self.include_oos_var).grid(row=1, column=4, columnspan=2, sticky="w", pady=3)
        ttk.Checkbutton(opt_box, text="Excel seçeneklerinde yakın eşleşme kullan", variable=self.fuzzy_var).grid(row=1, column=6, columnspan=2, sticky="w", pady=3)

        ttk.Separator(opt_box, orient="horizontal").grid(row=2, column=0, columnspan=8, sticky="ew", pady=(10, 8))
        manual_header = ttk.Frame(opt_box)
        manual_header.grid(row=3, column=0, columnspan=8, sticky="ew")
        manual_header.columnconfigure(0, weight=1)
        ttk.Label(
            manual_header,
            text="Excel'de boş kalabilecek diğer alanlar",
            font=("Segoe UI", 9, "bold"),
        ).grid(row=0, column=0, sticky="w")
        ttk.Button(manual_header, text="Alanları Yenile", command=self._load_manual_fields).grid(row=0, column=1, sticky="e")
        ttk.Label(
            opt_box,
            text="Bu bölümde değer girilen kolonlar, programın sayfadan dolduramadığı hücrelere varsayılan olarak yazılır.",
            foreground="#666",
        ).grid(row=4, column=0, columnspan=8, sticky="w", pady=(3, 6))

        manual_outer = ttk.Frame(opt_box)
        manual_outer.grid(row=5, column=0, columnspan=8, sticky="nsew")
        manual_outer.columnconfigure(0, weight=1)
        opt_box.rowconfigure(5, weight=1)
        self.manual_canvas = tk.Canvas(manual_outer, height=150, highlightthickness=1, highlightbackground="#ddd")
        self.manual_canvas.grid(row=0, column=0, sticky="nsew")
        self.manual_scrollbar = ttk.Scrollbar(manual_outer, orient="vertical", command=self.manual_canvas.yview)
        self.manual_scrollbar.grid(row=0, column=1, sticky="ns")
        self.manual_canvas.configure(yscrollcommand=self.manual_scrollbar.set)
        self.manual_fields_frame = ttk.Frame(self.manual_canvas, padding=(4, 4))
        self.manual_canvas_window = self.manual_canvas.create_window((0, 0), window=self.manual_fields_frame, anchor="nw")
        self.manual_fields_frame.bind("<Configure>", lambda _e: self.manual_canvas.configure(scrollregion=self.manual_canvas.bbox("all")))
        self.manual_canvas.bind("<Configure>", lambda e: self.manual_canvas.itemconfigure(self.manual_canvas_window, width=e.width))
        self._show_manual_placeholder("Excel dosyası seçildiğinde bu alanlar otomatik listelenir.")

        info = ttk.Label(
            main,
            text="Not: Program diğer renkleri otomatik tahmin etmez. Her renk için ayrı Trendyol URL'sini .txt dosyasına ayrı satır olarak ekleyin.",
            foreground="#555",
        )
        info.pack(anchor="w", pady=(0, 8))

        action_row = ttk.Frame(main)
        action_row.pack(fill="x", pady=(0, 8))
        self.run_button = ttk.Button(action_row, text="Excel'e Aktar", command=self._run)
        self.run_button.pack(side="left")
        ttk.Button(action_row, text="Logu Temizle", command=self._clear_log).pack(side="left", padx=(8, 0))

        log_box = ttk.LabelFrame(main, text="İşlem Logu", padding=8)
        log_box.pack(fill="both", expand=True)
        log_box.rowconfigure(0, weight=1)
        log_box.columnconfigure(0, weight=1)
        self.log_text = tk.Text(log_box, height=18, wrap="word")
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(log_box, orient="vertical", command=self.log_text.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scroll.set)

    def _toggle_source(self) -> None:
        mode = self.source_mode.get()
        if mode == "url":
            self.url_row.grid()
            self.txt_row.grid_remove()
        else:
            self.url_row.grid_remove()
            self.txt_row.grid()

    def _show_manual_placeholder(self, message: str) -> None:
        ttk = self.ttk
        for child in self.manual_fields_frame.winfo_children():
            child.destroy()
        self.manual_field_vars = {}
        ttk.Label(self.manual_fields_frame, text=message, foreground="#666").grid(row=0, column=0, sticky="w", padx=4, pady=4)

    def _clear_manual_value_fields(self) -> None:
        for child in self.manual_fields_frame.winfo_children():
            child.destroy()
        self.manual_field_vars = {}

    def _load_manual_fields(self) -> None:
        ttk = self.ttk
        from tkinter import messagebox
        xlsx_path = self.xlsx_var.get().strip()
        if not xlsx_path:
            self._show_manual_placeholder("Önce doldurulacak Excel dosyasını seçin.")
            return
        try:
            manual_headers, choices, defaults = load_template_manual_fields(xlsx_path)
        except Exception as exc:
            self._show_manual_placeholder("Excel alanları okunamadı.")
            messagebox.showerror("Excel alanları okunamadı", str(exc))
            return

        self._clear_manual_value_fields()
        self.manual_field_choices = choices
        if not manual_headers:
            self._show_manual_placeholder("Elle doldurulabilecek ek boş alan bulunamadı.")
            return

        ttk.Label(self.manual_fields_frame, text="Kolon", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", padx=4, pady=(0, 4))
        ttk.Label(self.manual_fields_frame, text="Varsayılan değer", font=("Segoe UI", 9, "bold")).grid(row=0, column=1, sticky="w", padx=4, pady=(0, 4))

        for idx, header in enumerate(manual_headers, start=1):
            ttk.Label(self.manual_fields_frame, text=header).grid(row=idx, column=0, sticky="w", padx=4, pady=2)
            var = self.tk.StringVar(value="" if defaults.get(header) is None else str(defaults.get(header)))
            values = [str(v) for v in choices.get(header, [])]
            if values:
                widget = self.ttk.Combobox(self.manual_fields_frame, textvariable=var, values=[""] + values, state="normal")
            else:
                widget = self.ttk.Entry(self.manual_fields_frame, textvariable=var)
            widget.grid(row=idx, column=1, sticky="ew", padx=4, pady=2)
            self.manual_field_vars[header] = var
        self.manual_fields_frame.columnconfigure(1, weight=1)
        self.manual_canvas.configure(scrollregion=self.manual_canvas.bbox("all"))

    def _get_manual_field_values(self) -> Dict[str, Any]:
        values: Dict[str, Any] = {}
        for header, var in self.manual_field_vars.items():
            raw = str(var.get()).strip()
            if raw:
                values[header] = raw
        return values

    def _browse_txt(self) -> None:
        from tkinter import filedialog
        path = filedialog.askopenfilename(
            title="URL listesi .txt dosyasını seç",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")],
        )
        if path:
            self.txt_var.set(path)

    def _browse_xlsx(self) -> None:
        from tkinter import filedialog
        path = filedialog.askopenfilename(
            title="Doldurulacak Excel dosyasını seç",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            self.xlsx_var.set(path)
            if not self.out_var.get().strip():
                p = Path(path)
                self.out_var.set(str(p.with_name(f"{p.stem}_dolu{p.suffix}")))
            self._load_manual_fields()

    def _browse_out_file(self) -> None:
        from tkinter import filedialog
        initial = self.out_var.get().strip()
        initialdir = str(Path(initial).parent) if initial else None
        initialfile = Path(initial).name if initial else "trendyol_dolu.xlsx"
        path = filedialog.asksaveasfilename(
            title="Çıktı Excel dosyasını seç",
            defaultextension=".xlsx",
            initialdir=initialdir,
            initialfile=initialfile,
            filetypes=[("Excel files", "*.xlsx")],
        )
        if path:
            self.out_var.set(path)

    def _browse_out_dir(self) -> None:
        from tkinter import filedialog
        path = filedialog.askdirectory(title="Çıktı klasörünü seç")
        if path:
            self.out_var.set(path)

    def _clear_log(self) -> None:
        self.log_text.delete("1.0", "end")

    def _parse_int(self, text: str, field_name: str) -> int:
        try:
            return int(str(text).strip())
        except ValueError as exc:
            raise RuntimeError(f"{field_name} tam sayı olmalı. Örnek: 2") from exc

    def _parse_float_or_text(self, text: str, default: Any) -> Any:
        raw = str(text).strip()
        if not raw:
            return default
        try:
            return float(raw.replace(",", "."))
        except ValueError:
            return raw

    def _build_config(self) -> ProgramConfig:
        mode = self.source_mode.get()
        if mode == "url":
            url = self.url_var.get().strip()
            if not url:
                raise RuntimeError("Trendyol URL alanı boş olamaz.")
            urls = [url]
        else:
            txt_path = self.txt_var.get().strip()
            if not txt_path:
                raise RuntimeError("URL listesi .txt dosya yolu boş olamaz.")
            if not Path(txt_path).expanduser().exists():
                raise RuntimeError(f"TXT dosyası bulunamadı: {txt_path}")
            urls = read_urls_from_txt(txt_path)
            if not urls:
                raise RuntimeError("TXT dosyasında okunabilir URL bulunamadı.")

        xlsx_path = self.xlsx_var.get().strip()
        if not xlsx_path:
            raise RuntimeError("Doldurulacak .xlsx dosya yolu boş olamaz.")
        if not Path(xlsx_path).expanduser().exists():
            raise RuntimeError(f"Excel dosyası bulunamadı: {xlsx_path}")

        shipping = self._parse_int(self.shipping_var.get(), "Sevkiyat süresi")
        stock = self._parse_int(self.stock_var.get(), "Stok")
        out_path = normalize_output_path(self.out_var.get().strip(), xlsx_path)
        self.out_var.set(out_path)

        config = ProgramConfig(
            url=urls[0],
            xlsx_path=str(Path(xlsx_path).expanduser()),
            out_path=str(Path(out_path).expanduser()),
            sevkiyat_suresi=shipping,
            model_prefix=self.prefix_var.get().strip() or DEFAULT_MODEL_PREFIX,
            stock=stock,
            desi=self._parse_float_or_text(self.desi_var.get(), DEFAULT_DESI),
            otv=self._parse_float_or_text(self.otv_var.get(), DEFAULT_OTV),
            fetch_all_colors=False,
            include_out_of_stock=bool(self.include_oos_var.get()),
            add_missing_size_rows=False,
            fuzzy_validation=bool(self.fuzzy_var.get()),
            source_mode=mode,
            urls=urls,
            manual_field_values=self._get_manual_field_values(),
        )
        config.model_resolver = lambda product, cfg: ask_model_base_gui(product, cfg, parent=self.root)
        return config

    def _run(self) -> None:
        from tkinter import messagebox
        old_stdout, old_stderr = sys.stdout, sys.stderr
        self.run_button.configure(state="disabled")
        self.root.update_idletasks()
        sys.stdout = GuiTextRedirector(self.log_text)
        sys.stderr = GuiTextRedirector(self.log_text)
        try:
            config = self._build_config()
            print("\nİşlem başlatıldı.")
            all_rows: List[Tuple[ParsedProduct, Dict[str, Any]]] = []
            all_warnings: List[str] = []
            total = len(config.urls) if config.urls else 1
            model_cache: Dict[str, str] = {}

            for idx, url in enumerate(config.urls or [config.url], start=1):
                try:
                    rows, warnings = process_one_url(url, config, idx, total, model_cache)
                    all_rows.extend(rows)
                    all_warnings.extend(warnings)
                except Exception as exc:
                    message = f"URL işlenemedi ({url}): {exc}"
                    all_warnings.append(message)
                    print(f"UYARI: {message}")
                    if total == 1:
                        raise
                self.root.update_idletasks()

            if not all_rows:
                raise RuntimeError("Excel'e yazılacak satır oluşturulamadı.")

            print(f"\nToplam Excel'e yazılacak satır sayısı: {len(all_rows)}")
            count, excel_warnings = fill_workbook(all_rows, config)
            all_warnings.extend(excel_warnings)

            print("\nTamamlandı.")
            print(f"Eklenen satır sayısı: {count}")
            print(f"Çıktı dosyası: {config.out_path}")

            if all_warnings:
                print("\nUyarılar:")
                for warning in all_warnings[:100]:
                    print(f"- {warning}")
                if len(all_warnings) > 100:
                    print(f"- ... {len(all_warnings) - 100} uyarı daha var")

            messagebox.showinfo("Tamamlandı", f"{count} satır eklendi.\n\nÇıktı:\n{config.out_path}")
        except Exception as exc:
            print(f"\nHATA: {exc}")
            messagebox.showerror("Hata", str(exc))
        finally:
            sys.stdout, sys.stderr = old_stdout, old_stderr
            self.run_button.configure(state="normal")


def run_gui() -> None:
    try:
        import tkinter as tk
    except Exception as exc:
        raise RuntimeError("Tkinter bulunamadı. Python kurulumunuzda Tkinter desteği olmalı.") from exc
    root = tk.Tk()
    app = TrendyolExcelGui(root)
    root.mainloop()


if __name__ == "__main__":
    try:
        # GUI varsayılan olarak açılır. Eski konsol akışı gerekirse: python trendyol_to_xlsx_v8_gui.py --console
        if "--console" in sys.argv:
            main()
        else:
            run_gui()
    except KeyboardInterrupt:
        print("\nİşlem kullanıcı tarafından durduruldu.")
    except Exception as exc:
        print(f"\nHATA: {exc}", file=sys.stderr)
        raise
