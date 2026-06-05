"""Main runner module that orchestrates the entire framework pipeline."""

import logging
from dataclasses import dataclass, field

from excel_test_automation.config import FrameworkConfig
from excel_test_automation.excel_reader import ParameterRow, read_parameters
from excel_test_automation.http_executor import RequestResult, execute_put
from excel_test_automation.value_mapper import (
    CommitmentCategoryMapper, MapperRegistry, TargetCoverageMapper, TermPreferenceMapper, UsageProfileMapper,
)
from excel_test_automation.test_executor import run_test, run_test_rcud, run_test_scud

logger = logging.getLogger(__name__)


@dataclass
class RowResult:
    row_number: int
    results: list[RequestResult] = field(default_factory=list)


def _create_default_registry() -> MapperRegistry:
    registry = MapperRegistry()
    registry.register("usage-profile", UsageProfileMapper())
    registry.register("target-strategy", TargetCoverageMapper())
    registry.register("term", TermPreferenceMapper())
    return registry


def _get_cell_value_for_mapper(row: ParameterRow, preference_type: str):
    return {"usage-profile": row.col_b, "target-strategy": row.col_c, "term": row.col_d}.get(preference_type)


def run(config: FrameworkConfig, registry: MapperRegistry | None = None) -> list[RowResult]:
    """Run preference updates only (no test execution)."""
    config.validate()
    rows = read_parameters(config)
    if not rows:
        return []
    if registry is None:
        registry = _create_default_registry()
    mappers = registry.get_mappers()
    all_results: list[RowResult] = []

    for row in rows:
        row_result = RowResult(row_number=row.row_number)
        for pref_type, mapper in mappers:
            cell_value = _get_cell_value_for_mapper(row, pref_type)
            payload_obj = mapper.map(cell_value, config.global_preference_id)
            if payload_obj is None:
                row_result.results.append(RequestResult(pref_type, False, None, "Skipped"))
                continue
            result = execute_put(config.api_url, payload_obj.payload, config.timeout_seconds, pref_type)
            row_result.results.append(result)

        # Commitment category: 2 separate requests (compute_engine + cloud_sql)
        cc_mapper = CommitmentCategoryMapper()
        ce_pref_id = config.compute_engine_pref_id or config.global_preference_id
        cs_pref_id = config.cloud_sql_pref_id or config.global_preference_id
        payloads = cc_mapper.map_all(row.col_e, ce_pref_id, cs_pref_id)
        if payloads is None:
            row_result.results.append(RequestResult("commitment-category", False, None, "Skipped"))
        else:
            for payload_obj in payloads:
                service = payload_obj.payload.get("service", "")
                result = execute_put(config.api_url, payload_obj.payload, config.timeout_seconds, f"commitment-category({service})")
                row_result.results.append(result)

        all_results.append(row_result)
    return all_results


def run_full_test(config: FrameworkConfig, row_number: int, org_id: str, user_id: str, registry: MapperRegistry | None = None) -> RowResult:
    """Run full test for a single row: update preferences + run all 3 test APIs."""
    config.validate()
    rows = read_parameters(config)
    row = next((r for r in rows if r.row_number == row_number), None)
    if row is None:
        raise ValueError(f"Row {row_number} not found")

    if registry is None:
        registry = _create_default_registry()
    mappers = registry.get_mappers()
    row_result = RowResult(row_number=row.row_number)

    # Step 1: Update preferences
    logger.info(f"Row {row.row_number}: Updating test parameters...")
    for pref_type, mapper in mappers:
        cell_value = _get_cell_value_for_mapper(row, pref_type)
        payload_obj = mapper.map(cell_value, config.global_preference_id)
        if payload_obj is None:
            row_result.results.append(RequestResult(pref_type, False, None, "Skipped"))
            continue
        result = execute_put(config.api_url, payload_obj.payload, config.timeout_seconds, pref_type)
        row_result.results.append(result)
        if result.success:
            logger.info(f"Row {row.row_number}: {pref_type} updated (HTTP {result.status_code})")
        else:
            logger.error(f"Row {row.row_number}: {pref_type} failed — {result.error_message}")

    # Commitment category: 2 separate requests (compute_engine + cloud_sql)
    cc_mapper = CommitmentCategoryMapper()
    ce_pref_id = config.compute_engine_pref_id or config.global_preference_id
    cs_pref_id = config.cloud_sql_pref_id or config.global_preference_id
    payloads = cc_mapper.map_all(row.col_e, ce_pref_id, cs_pref_id)
    if payloads is None:
        row_result.results.append(RequestResult("commitment-category", False, None, "Skipped"))
    else:
        for payload_obj in payloads:
            service = payload_obj.payload.get("service", "")
            label = f"commitment-category({service})"
            result = execute_put(config.api_url, payload_obj.payload, config.timeout_seconds, label)
            row_result.results.append(result)
            if result.success:
                logger.info(f"Row {row.row_number}: {label} updated (HTTP {result.status_code})")
            else:
                logger.error(f"Row {row.row_number}: {label} failed — {result.error_message}")

    # Step 2: target-all
    logger.info(f"Row {row.row_number}: Running target-all test...")
    test_result = run_test(config, org_id, user_id, str(row.col_b), row.row_number)
    if test_result.api_success:
        logger.info(f"Row {row.row_number}: target-all succeeded (HTTP {test_result.api_status_code})")
    else:
        logger.error(f"Row {row.row_number}: target-all failed — {test_result.api_error}")

    # Step 3: RCUD
    logger.info(f"Row {row.row_number}: Running RCUD test...")
    rcud = run_test_rcud(config, org_id, user_id, str(row.col_b), row.row_number)
    if rcud.api_success:
        logger.info(f"Row {row.row_number}: RCUD succeeded (HTTP {rcud.api_status_code})")
    else:
        logger.error(f"Row {row.row_number}: RCUD failed — {rcud.api_error}")

    # Step 4: SCUD
    logger.info(f"Row {row.row_number}: Running SCUD test...")
    scud = run_test_scud(config, org_id, user_id, str(row.col_b), row.row_number)
    if scud.api_success:
        logger.info(f"Row {row.row_number}: SCUD succeeded (HTTP {scud.api_status_code})")
    else:
        logger.error(f"Row {row.row_number}: SCUD failed — {scud.api_error}")

    return row_result


def run_all_rows(config: FrameworkConfig, org_id: str, user_id: str, registry: MapperRegistry | None = None) -> list[RowResult]:
    """Run the full test pipeline for all rows."""
    config.validate()
    rows = read_parameters(config)
    if not rows:
        logger.info("No parameter rows found.")
        return []

    logger.info(f"Found {len(rows)} test rows (rows {rows[0].row_number}-{rows[-1].row_number})")
    all_results: list[RowResult] = []

    for i, row in enumerate(rows):
        logger.info(f"{'='*50}")
        logger.info(f"Processing row {row.row_number} ({i+1}/{len(rows)})...")
        result = run_full_test(config, row.row_number, org_id, user_id, registry)
        all_results.append(result)
        logger.info(f"Row {row.row_number} complete.")

    return all_results
