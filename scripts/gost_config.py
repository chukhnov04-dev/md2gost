"""Load and validate md2gost YAML configuration files."""
from collections.abc import Mapping
from pathlib import Path

import yaml


class ConfigError(ValueError):
    """The user configuration cannot be used."""


REQUIRED_SECTIONS = (
    "document", "font", "page", "paragraph", "heading", "header", "footer",
    "figure", "table", "equation", "crossref", "contents", "title_page",
    "bibliography",
)

REQUIRED_SETTINGS = {
    "document": ("author", "title"),
    "font": ("family", "mono", "size_pt", "size_pt_small"),
    "page": ("margin_left_cm", "margin_right_cm", "margin_top_cm", "margin_bottom_cm"),
    "paragraph": ("line_spacing", "first_line_indent_cm", "justify"),
    "figure": ("caption_template", "numbering", "ref_word"),
    "table": ("caption_template", "numbering", "ref_word"),
    "equation": ("numbering", "number_template", "ref_word"),
}

ENUM_SETTINGS = {
    "footer.page_number_align": ("left", "center", "right"),
    "figure.numbering": ("continuous", "by_section"),
    "table.numbering": ("continuous", "by_section"),
    "equation.numbering": ("continuous", "by_section"),
}

NUMERIC_SETTINGS = (
    "font.size_pt", "font.size_pt_small",
    "page.margin_left_cm", "page.margin_right_cm",
    "page.margin_top_cm", "page.margin_bottom_cm",
    "paragraph.line_spacing", "paragraph.first_line_indent_cm",
    "header.font_size_pt", "footer.font_size_pt",
    "figure.border_width_pt", "table.border_width_pt",
    "heading.number_depth", "contents.depth",
    "title_page.gap_before_title_pt", "title_page.gap_before_signatures_pt",
)

BOOLEAN_SETTINGS = (
    "paragraph.justify",
    "heading.auto_number", "heading.dot_after_number", "heading.uppercase_level1",
    "heading.bold", "heading.page_break_before_level1",
    "header.enabled", "header.rule", "footer.enabled",
    "figure.border", "table.border", "crossref.word_ref_fields",
    "contents.enabled", "contents.fill_pages", "title_page.enabled",
    "bibliography.link_citations",
)

POSITIVE_NUMERIC_SETTINGS = (
    "font.size_pt", "font.size_pt_small",
    "page.margin_left_cm", "page.margin_right_cm",
    "page.margin_top_cm", "page.margin_bottom_cm",
    "paragraph.line_spacing", "header.font_size_pt", "footer.font_size_pt",
)

NONNEGATIVE_NUMERIC_SETTINGS = (
    "paragraph.first_line_indent_cm", "figure.border_width_pt", "table.border_width_pt",
    "title_page.gap_before_title_pt", "title_page.gap_before_signatures_pt",
)

INTEGER_RANGES = {
    "heading.number_depth": (1, 9),
    "contents.depth": (1, 9),
}

HEADER_SLOTS = ("savedate", "date", "filename", "author", "none")


def load_config(path: Path) -> dict:
    """Return a validated configuration mapping."""
    try:
        cfg = yaml.safe_load(path.read_text(encoding="utf-8"))
    except (OSError, yaml.YAMLError) as exc:
        raise ConfigError(str(exc)) from exc
    if not isinstance(cfg, Mapping):
        raise ConfigError("root must be a mapping")
    cfg = dict(cfg)
    for section in REQUIRED_SECTIONS:
        if section not in cfg:
            raise ConfigError(f"missing required section '{section}'")
        if not isinstance(cfg[section], Mapping):
            raise ConfigError(f"section '{section}' must be a mapping")
    for section, settings in REQUIRED_SETTINGS.items():
        for setting in settings:
            if setting not in cfg[section]:
                raise ConfigError(f"missing required setting '{section}.{setting}'")
    for setting_path, values in ENUM_SETTINGS.items():
        section, setting = setting_path.split(".", 1)
        if cfg[section].get(setting) not in values:
            raise ConfigError(f"{setting_path} must be one of: {', '.join(values)}")
    for setting_path in NUMERIC_SETTINGS:
        section, setting = setting_path.split(".", 1)
        value = cfg[section].get(setting)
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ConfigError(f"{setting_path} must be a number")
    for setting_path in POSITIVE_NUMERIC_SETTINGS:
        section, setting = setting_path.split(".", 1)
        if cfg[section][setting] <= 0:
            raise ConfigError(f"{setting_path} must be greater than zero")
    for setting_path in NONNEGATIVE_NUMERIC_SETTINGS:
        section, setting = setting_path.split(".", 1)
        if cfg[section][setting] < 0:
            raise ConfigError(f"{setting_path} must not be negative")
    for setting_path, (minimum, maximum) in INTEGER_RANGES.items():
        section, setting = setting_path.split(".", 1)
        value = cfg[section][setting]
        if not isinstance(value, int) or isinstance(value, bool) or not minimum <= value <= maximum:
            raise ConfigError(f"{setting_path} must be an integer from {minimum} to {maximum}")
    for setting_path in BOOLEAN_SETTINGS:
        section, setting = setting_path.split(".", 1)
        if not isinstance(cfg[section].get(setting), bool):
            raise ConfigError(f"{setting_path} must be a boolean")
    for slot in ("left", "center", "right"):
        value = cfg["header"].get(slot)
        if not isinstance(value, str) or (value not in HEADER_SLOTS and not value.startswith("text:")):
            raise ConfigError(f"header.{slot} must be a header slot")
    return cfg
