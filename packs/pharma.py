"""Pharma and traditional Chinese medicine (TCM) domain rule pack."""

from __future__ import annotations

from packs.base import Pack


PACK = Pack(
    name="pharma",
    description="医药与中药饮片行业专属规则包（品种/药材/饮片厂表头映射、实体前缀与行业组织后缀）。",
    field_mapping={
        "饮片厂": "supplier",
        "品种": "drug_name",
        "药材": "drug_name",
        "品名": "drug_name",
        "通用名": "drug_name",
    },
    field_routing={
        # canonical -> (category, domain, prefix, action)
        "drug_name": ("PHARMA_ENTITY", "PHARMA_ENTITY", "DRUG", "TOKENIZE"),
    },
    category_prefix_map={
        "PHARMA_ENTITY": "DRUG",
    },
    category_domain_map={
        "PHARMA_ENTITY": "PHARMA_ENTITY",
    },
    org_supplier_hints=("饮片厂", "饮片企业", "合作社"),
    org_suffixes=(
        "中药材种植专业合作社",
        "种植专业合作社",
        "专业合作社",
        "中药材种植有限公司",
        "中药材开发有限公司",
        "中药材有限公司",
        "合作社",
        "香料行",
        "药行",
    ),
    token_prefixes=("DRUG",),
)
