"""Centralized paths for hg-ppt-generator skill."""
import os

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(SKILL_DIR, "data")
TEMPLATES_DIR = os.path.join(SKILL_DIR, "templates")

TEMPLATE_PPTX = os.path.join(TEMPLATES_DIR, "template-101.pptx")
SCHEMA_JSON = os.path.join(DATA_DIR, "templates_schema.json")
CLASSIFIED_JSON = os.path.join(DATA_DIR, "templates_classified.json")
CORE_SLOTS_JSON = os.path.join(DATA_DIR, "templates_core_slots.json")
TAGGED_JSON = os.path.join(DATA_DIR, "templates_tagged.json")
SLOT_INDEX_JSON = os.path.join(DATA_DIR, "slot_index.json")
MANUAL_INDEX_MD = os.path.join(DATA_DIR, "manual_index.md")

MERGED_SLOT_INDEX = os.path.join(DATA_DIR, "slot_index_merged.json")
BUSINESS_PPTX = os.path.join(TEMPLATES_DIR, "template-096.pptx")

GREY_TEMPLATE = os.path.join(TEMPLATES_DIR, "海光模板-灰色背景.pptx")
BLUE_TEMPLATE = os.path.join(TEMPLATES_DIR, "海光模板-蓝色背景.pptx")

POOL_EXCLUSIONS = os.path.join(DATA_DIR, "pool_exclusions.json")
