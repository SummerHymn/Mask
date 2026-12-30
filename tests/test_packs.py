"""Lightweight unit tests for the packs/ extension architecture."""

from __future__ import annotations

import ast
import sys
from pathlib import Path

import openpyxl
import pytest

from core.classifier import ColumnClassifier
from core.fuzzy_alert import COMMON_ORG_SUFFIXES, normalize_entity
from core.pipeline import (
    _GENERIC_FINANCIAL_HEADERS,
    _HEADER_ABOVE_KV_LABELS,
    STANDARD_FIELD_MAPPING,
    STANDARD_FIELD_ROUTING,
    desensitize_xlsx,
    normalize_headers,
)
from core.restorer import Restorer
from packs import (
    BUILTIN_PACKS,
    DEFAULT_PACK_NAMES,
    Pack,
    get_active_packs,
    get_active_rules,
    load_packs,
    merge_packs,
    register_pack,
    reset_active_packs,
    use_packs,
)

PROJECT_ROOT = Path(__file__).resolve().parents[1]
PACKS_DIR = PROJECT_ROOT / "packs"


def test_packs_have_zero_core_or_third_party_dependencies() -> None:
    py_files = sorted(PACKS_DIR.glob("*.py"))
    assert py_files
    for path in py_files:
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    root = alias.name.split(".")[0]
                    assert root != "core", f"{path.name} must not import core"
                    assert root == "packs" or root in sys.stdlib_module_names, alias.name
            elif isinstance(node, ast.ImportFrom):
                assert node.level == 0, f"{path.name} should use absolute imports"
                mod = node.module or ""
                root = mod.split(".")[0]
                assert root != "core", f"{path.name} must not import core"
                assert root == "packs" or root in sys.stdlib_module_names, mod


def test_default_packs_match_legacy_rule_exports() -> None:
    assert DEFAULT_PACK_NAMES == ("generic_finance", "pharma")
    assert set(BUILTIN_PACKS) == {"generic_finance", "pharma"}
    assert [p.name for p in get_active_packs()] == ["generic_finance", "pharma"]

    rules = get_active_rules()
    assert rules.field_mapping == STANDARD_FIELD_MAPPING
    assert rules.field_routing == STANDARD_FIELD_ROUTING
    assert rules.preserved_headers == _GENERIC_FINANCIAL_HEADERS
    assert rules.header_above_kv_labels == _HEADER_ABOVE_KV_LABELS
    assert rules.org_suffixes == COMMON_ORG_SUFFIXES
    assert len(rules.field_mapping) == 32
    assert len(rules.field_routing) == 12
    assert len(rules.preserved_headers) == 34
    assert len(rules.header_above_kv_labels) == 11
    assert len(rules.org_suffixes) == 15


def test_disable_pharma_pack_removes_only_pharma_rules() -> None:
    with use_packs(["generic_finance"]):
        assert normalize_headers({1: "供应商", 2: "饮片厂", 3: "品种"}) == {
            1: "supplier",
            2: "饮片厂",
            3: "品种",
        }
        clf = ColumnClassifier()
        assert "PHARMA_ENTITY" not in clf.prefix_map
        assert "PHARMA_ENTITY" not in clf.domain_map
        assert "饮片厂" not in clf.org_supplier_hints
        assert "供应商" in clf.org_supplier_hints

        assert normalize_entity("百盛药行") == "百盛药行"
        assert normalize_entity("百盛商贸有限公司") == "百盛"

    # Restored automatically after context exit
    assert normalize_headers({1: "饮片厂", 2: "品种"}) == {1: "supplier", 2: "drug_name"}
    assert normalize_entity("百盛药行") == "百盛"


def test_zero_packs_core_pipeline_and_classifier_still_work(tmp_path: Path) -> None:
    src = tmp_path / "generic.xlsx"
    out = tmp_path / "masked.xlsx"
    vault = tmp_path / "vault.db"
    audit = tmp_path / "audit.md"
    guide = tmp_path / "howtoread_local.md"
    restored = tmp_path / "restored.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["项目", "手机号", "金额", "是否有效"])
    ws.append(["Alpha", "13812345678", 100.0, "是"])
    ws.append(["Beta", "13987654321", 200.0, "否"])
    ws.append(["Gamma", "13700001111", 300.0, "是"])
    wb.save(str(src))
    wb.close()

    with use_packs([]):
        assert get_active_packs() == []
        assert normalize_headers({1: "供应商", 2: " 金额 "}) == {1: "供应商", 2: "金额"}
        assert normalize_entity("某某商贸有限公司") == "某某商贸有限公司"

        clf = ColumnClassifier()
        assert clf.prefix_map.keys() == {"DIRECT_ID", "ORG_SPACE", "FLAG", "FREE_TEXT"}
        assert clf.classify(2, "联系信息", ["13812345678", "13987654321", "13700001111"]).action == "TOKENIZE"
        assert clf.classify(4, "状态", ["是", "否", "是"]).action == "KEEP"

        result = desensitize_xlsx(
            input_path=src,
            output_path=out,
            vault_path=vault,
            audit_path=audit,
            howtoread_path=guide,
            scale_factor=2.0,
        )

    assert Path(result["output_path"]).exists()
    assert Path(result["values_view_path"]).exists()
    assert Path(result["howtoread_llm_path"]).exists()

    # With no packs loaded, even standard finance header "项目" is masked to COL_01
    m_wb = openpyxl.load_workbook(str(out), data_only=False)
    m_ws = m_wb["Sheet1"]
    assert m_ws["A1"].value == "COL_01"
    assert m_ws["B2"].value != "13812345678"
    assert m_ws["C2"].value == 200.0
    m_wb.close()

    stats = Restorer(vault).restore_file(out, restored)
    assert stats.header_restorations > 0
    r_wb = openpyxl.load_workbook(str(restored), data_only=False)
    r_ws = r_wb["Sheet1"]
    assert r_ws["A1"].value == "项目"
    assert r_ws["B2"].value == "13812345678"
    assert r_ws["C2"].value == 100.0
    r_wb.close()


def test_custom_pack_extension_and_unknown_pack_error(tmp_path: Path) -> None:
    custom = Pack(
        name="tmp_bank_kv_demo",
        field_mapping={"IBAN": "bank_account"},
        header_above_kv_labels=("IBAN",),
    )
    register_pack(custom)
    try:
        src = tmp_path / "stmt.xlsx"
        out = tmp_path / "stmt_masked.xlsx"
        vault = tmp_path / "stmt_vault.db"
        audit = tmp_path / "stmt_audit.md"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Stmt"
        ws.append(["IBAN: DE89370400440532013000", None, None])
        ws.append(["Date", "Memo", "Amount"])
        ws.append(["2026-01-01", "RefA", 100.0])
        ws.append(["2026-01-02", "RefB", 250.0])
        ws.append(["2026-01-03", "RefC", 300.0])
        wb.save(str(src))
        wb.close()

        with use_packs(["generic_finance", "tmp_bank_kv_demo"]):
            assert normalize_headers({1: "IBAN"}) == {1: "bank_account"}
            desensitize_xlsx(src, out, vault, audit, scale_factor=1.5)

        m_wb = openpyxl.load_workbook(str(out), data_only=False)
        assert "DE89370400440532013000" not in str(m_wb["Stmt"]["A1"].value)
        m_wb.close()
    finally:
        reset_active_packs()
        # Clean up temporary registration from test module state
        from packs import _PACK_REGISTRY

        _PACK_REGISTRY.pop("tmp_bank_kv_demo", None)

    with pytest.raises(KeyError):
        load_packs(["non_existent_pack"])

    merged = merge_packs([Pack(name="a", field_mapping={"x": "y"}), Pack(name="b", field_mapping={"x": "z"})])
    assert merged.field_mapping["x"] == "z"
