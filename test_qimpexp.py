"""
test_qimpexp.py - Full test suite for QImpExp.
Standard library only: unittest, tempfile, pathlib.
"""

import argparse
import contextlib
import io
import json
import sys
import tempfile
import unittest
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from unittest import mock

from parsers import (
    _parse_date_value, _parse_decimal, _parse_row_values,
    reconstruct_share_balances, apply_date_filter,
    load_account_periods, load_security_map,
    resolve_account, resolve_security,
    load_workbook_transactions,
    save_account_periods, save_security_map,
)
from qif_writer import (
    _fmt_date, _fmt_amount, _fmt_decimal,
    _build_qif_block, build_qif_records, write_qif_files,
    format_qif_dry_run, _build_filename,
)
from ca_calendar import (
    canadian_holidays, next_trading_day, prev_trading_day, is_trading_day,
)
from qif_importer import (
    _find_last_data_row, _parse_cell_date, import_qif_to_acb, parse_qif_file,
)
from qimpexp import (
    _collect_export_options, _resolve_date_range, run_export_pipeline,
)


# ---------------------------------------------------------------------------
# xlsx builder helper
# ---------------------------------------------------------------------------

def _make_xlsx(sheets_data):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet_name, rows in sheets_data:
        ws = wb.create_sheet(title=sheet_name)
        ws.append(["Date","Transaction","Price / Share","Shares","Commission",
                   "Capital Gains","Share Balance","ACB Change","ACB","ACB / Share"])
        for r in rows:
            ws.append(list(r) + [None] * (10 - len(r)))
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
        path = Path(f.name)
    wb.save(str(path)); return path


# ---------------------------------------------------------------------------
# Canadian calendar tests
# ---------------------------------------------------------------------------

class TestCanadianCalendar(unittest.TestCase):
    def test_easter_good_friday_2025(self):
        h = canadian_holidays(2025)
        self.assertIn(date(2025, 4, 18), h)   # Good Friday

    def test_victoria_day_2025(self):
        h = canadian_holidays(2025)
        self.assertIn(date(2025, 5, 19), h)

    def test_labour_day_2025(self):
        h = canadian_holidays(2025)
        self.assertIn(date(2025, 9, 1), h)

    def test_thanksgiving_2025(self):
        h = canadian_holidays(2025)
        self.assertIn(date(2025, 10, 13), h)

    def test_christmas_boxing_2025(self):
        h = canadian_holidays(2025)
        self.assertIn(date(2025, 12, 25), h)
        self.assertIn(date(2025, 12, 26), h)

    def test_next_trading_day_skips_weekend(self):
        # Friday -> Monday (no holiday)
        fri = date(2025, 3, 7)   # regular Friday
        self.assertEqual(next_trading_day(fri), date(2025, 3, 10))

    def test_next_trading_day_skips_good_friday(self):
        # Apr 17 (Thu) -> Apr 21 (Mon), skipping Good Friday Apr 18 + weekend
        # Easter Monday is NOT a TSX holiday
        self.assertEqual(next_trading_day(date(2025, 4, 17)), date(2025, 4, 21))

    def test_next_trading_day_year_boundary(self):
        # Dec 31 2025 (Wed) -> Jan 2 2026 (Fri), skipping Jan 1 2026 (New Year's Day)
        self.assertEqual(next_trading_day(date(2025, 12, 31)), date(2026, 1, 2))

    def test_prev_trading_day(self):
        mon = date(2025, 3, 10)  # Monday
        self.assertEqual(prev_trading_day(mon), date(2025, 3, 7))

    def test_roundtrip(self):
        trade = date(2025, 6, 12)   # Thursday
        settlement = next_trading_day(trade)
        self.assertEqual(prev_trading_day(settlement), trade)

    def test_saturday_not_trading(self):
        self.assertFalse(is_trading_day(date(2025, 3, 8)))

    def test_holiday_not_trading(self):
        self.assertFalse(is_trading_day(date(2025, 4, 18)))   # Good Friday

    def test_regular_weekday_is_trading(self):
        self.assertTrue(is_trading_day(date(2025, 3, 10)))

    def test_new_years_day_saturday_observed_on_monday_2022(self):
        # New Year's Day 2022 falls on Saturday -> TSX observes Monday Jan 3.
        h = canadian_holidays(2022)
        self.assertIn(date(2022, 1, 3), h)
        self.assertNotIn(date(2021, 12, 31), h)
        self.assertTrue(is_trading_day(date(2021, 12, 31)))
        self.assertFalse(is_trading_day(date(2022, 1, 3)))
        self.assertEqual(prev_trading_day(date(2022, 1, 4)), date(2021, 12, 31))

    def test_canada_day_saturday_observed_on_monday_2023(self):
        # Canada Day 2023 falls on Saturday -> TSX observes Monday Jul 3.
        h = canadian_holidays(2023)
        self.assertIn(date(2023, 7, 3), h)
        self.assertNotIn(date(2023, 6, 30), h)
        self.assertTrue(is_trading_day(date(2023, 6, 30)))
        self.assertFalse(is_trading_day(date(2023, 7, 3)))

    def test_christmas_boxing_2026(self):
        # 2026: Fri Dec 25 = Christmas, Mon Dec 28 = Boxing Day.
        h = canadian_holidays(2026)
        self.assertIn(date(2026, 12, 25), h)
        self.assertIn(date(2026, 12, 28), h)
        self.assertFalse(is_trading_day(date(2026, 12, 28)))
        self.assertEqual(next_trading_day(date(2026, 12, 24)), date(2026, 12, 29))
        self.assertEqual(prev_trading_day(date(2026, 12, 29)), date(2026, 12, 24))

    def test_christmas_boxing_2027(self):
        # 2027: Sat Dec 25 -> Mon Dec 27 = Christmas, Sun Dec 26 -> Tue Dec 28 = Boxing.
        h = canadian_holidays(2027)
        self.assertIn(date(2027, 12, 27), h)
        self.assertIn(date(2027, 12, 28), h)
        self.assertNotIn(date(2027, 12, 25), h)
        self.assertFalse(is_trading_day(date(2027, 12, 27)))
        self.assertFalse(is_trading_day(date(2027, 12, 28)))
        self.assertEqual(next_trading_day(date(2027, 12, 24)), date(2027, 12, 29))


# ---------------------------------------------------------------------------
# Date parsing
# ---------------------------------------------------------------------------

class TestParseDateValue(unittest.TestCase):
    def test_datetime(self):
        self.assertEqual(_parse_date_value(datetime(2023, 3, 15)), date(2023, 3, 15))

    def test_date(self):
        self.assertEqual(_parse_date_value(date(2023, 3, 15)), date(2023, 3, 15))

    def test_iso(self):
        self.assertEqual(_parse_date_value("2023-03-15"), date(2023, 3, 15))

    def test_abbrev_month(self):
        self.assertEqual(_parse_date_value("2025-Apr-01"), date(2025, 4, 1))
        self.assertEqual(_parse_date_value("2025-Dec-30"), date(2025, 12, 30))

    def test_none(self):
        self.assertIsNone(_parse_date_value(None))

    def test_empty(self):
        self.assertIsNone(_parse_date_value(""))

    def test_header(self):
        self.assertIsNone(_parse_date_value("Date"))

    def test_excel_serial_anchors(self):
        # Serials take the data_only-numeric path (General-format cells).
        self.assertEqual(_parse_date_value(61), date(1900, 3, 1))
        self.assertEqual(_parse_date_value("61"), date(1900, 3, 1))
        self.assertEqual(_parse_date_value(45658), date(2025, 1, 1))
        self.assertEqual(_parse_date_value(1), date(1900, 1, 1))

    def test_excel_serial_nonpositive_returns_none(self):
        self.assertIsNone(_parse_date_value(0))
        self.assertIsNone(_parse_date_value(-5))
        
class TestParseDecimal(unittest.TestCase):
    def test_parenthetical_negative(self):
        self.assertEqual(_parse_decimal("(85.05)"), Decimal("-85.05"))
        self.assertEqual(_parse_decimal("(1,234.56)"), Decimal("-1234.56"))

    def test_integer(self):
        self.assertEqual(_parse_decimal("100"), Decimal("100"))

    def test_float_string(self):
        self.assertEqual(_parse_decimal("31.88"), Decimal("31.88"))

    def test_empty_returns_none(self):
        self.assertIsNone(_parse_decimal(""))

    def test_none_returns_none(self):
        self.assertIsNone(_parse_decimal(None))

    def test_negative(self):
        self.assertEqual(_parse_decimal("-85.05"), Decimal("-85.05"))

    def test_comma_thousands(self):
        self.assertEqual(_parse_decimal("1,234.56"), Decimal("1234.56"))

# ---------------------------------------------------------------------------
# Account periods test
# ---------------------------------------------------------------------------

class TestAccountPeriods(unittest.TestCase):
    def test_overlap_raises(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json",
                                         delete=False, encoding="utf-8") as f:
            json.dump({"VBAL": [
                {"account": "TDDI", "start": "2020-01-01", "end": "2022-12-31"},
                {"account": "WS",   "start": "2022-06-01", "end": None},
            ]}, f)
            path = Path(f.name)
        try:
            with self.assertRaises(ValueError, msg="overlapping"):
                load_account_periods(path)
        finally:
            path.unlink()

    def test_open_ended_not_last_raises(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json",
                                         delete=False, encoding="utf-8") as f:
            json.dump({"VBAL": [
                {"account": "TDDI", "start": "2020-01-01"},          # open-ended
                {"account": "WS",   "start": "2023-01-01", "end": None},
            ]}, f)
            path = Path(f.name)
        try:
            with self.assertRaises(ValueError, msg="open-ended"):
                load_account_periods(path)
        finally:
            path.unlink()


# ---------------------------------------------------------------------------
# ROC share fix — the critical bug
# ---------------------------------------------------------------------------

class TestROCShareFix(unittest.TestCase):
    """
    ROC rows must ALWAYS use share balance (col G or running balance),
    never col D.  A warning must be emitted when col D is populated.
    """

    def _parse_roc(self, per_unit, col_d, col_g):
        warnings = []
        txn, warn = _parse_row_values(
            datetime(2025, 12, 30), "ROC", str(per_unit),
            str(col_d) if col_d is not None else None,
            None, str(col_g) if col_g is not None else None,
            "ZCN", 112, warnings,
        )
        return txn, warn, warnings

    def test_col_d_ignored_when_col_g_present(self):
        txn, _, _ = self._parse_roc(-0.02, 101, "4252.4966")
        # col D should be discarded; shares should be None until reconstruct
        self.assertIsNone(txn["shares"])
        self.assertEqual(txn["col_g_balance"], Decimal("4252.4966"))

    def test_warning_emitted_when_col_d_nonempty(self):
        _, _, warnings = self._parse_roc(-0.02, 101, "4252.4966")
        self.assertTrue(any("col D ignored" in w for w in warnings))

    def test_reconstruct_uses_col_g(self):
        warnings = []
        txn, _, _ = self._parse_roc(-0.02, 101, "4252.4966")
        result, _ = reconstruct_share_balances([txn])
        t = result[0]
        self.assertEqual(t["shares"], Decimal("4252.4966"))
        self.assertEqual(t["total_amount"], Decimal("-85.05"))

    def test_phantom_amount_correct(self):
        # Phantom: per_unit < 0, balance 4252.4966 -> amount = -85.05
        warnings = []
        txn, _, _ = self._parse_roc(-0.02, 101, "4252.4966")
        result, _ = reconstruct_share_balances([txn])
        self.assertEqual(result[0]["total_amount"], Decimal("-85.05"))

    def test_roc_amount_correct(self):
        # Regular ROC: per_unit > 0
        warnings = []
        txn, _, _ = self._parse_roc("0.0062017", 102, "4252.4966")
        result, _ = reconstruct_share_balances([txn])
        # 0.0062017 * 4252.4966 = 26.37 (rounded)
        self.assertEqual(result[0]["total_amount"], Decimal("26.37"))

    def test_no_col_d_no_warning(self):
        # When col D is blank, no warning about it
        warnings = []
        txn, _, warnings2 = self._parse_roc(0.05, None, "1000")
        self.assertFalse(any("col D ignored" in w for w in warnings2))

    def test_fallback_to_running_balance_when_no_col_g(self):
        # No col G -> use running balance from prior Buy rows
        w = []
        buy, _ = _parse_row_values(
            datetime(2023, 1, 15), "Buy", "30", "100", "9.99", None, "VBAL", 2, w
        )
        roc_txn, _ = _parse_row_values(
            datetime(2023, 12, 31), "ROC", "0.05", None, None, None, "VBAL", 3, w
        )
        result, _ = reconstruct_share_balances([buy, roc_txn])
        roc = [t for t in result if t["normalized_action"] == "RtrnCapX"][0]
        self.assertEqual(roc["shares"], Decimal("100"))
        self.assertEqual(roc["total_amount"], Decimal("5.00"))

    def test_col_g_zero_falls_back_to_running_balance(self):
        """col_g == 0 must fall back to running balance, not trigger zero-share skip."""
        w = []
        buy, _ = _parse_row_values(
            datetime(2023, 1, 15), "Buy", "30", "100", None, None, "VBAL", 2, w
        )
        roc_txn, _ = _parse_row_values(
            datetime(2023, 12, 31), "ROC", "0.05", None, None, "0", "VBAL", 3, w
        )
        # col_g == 0: should fall through to running_balance (100), not skip
        result, warns = reconstruct_share_balances([buy, roc_txn])
        roc = [t for t in result if t["normalized_action"] == "RtrnCapX"]
        self.assertEqual(len(roc), 1)          # must NOT be skipped
        self.assertEqual(roc[0]["shares"], Decimal("100"))


# ---------------------------------------------------------------------------
# Negative balance warning
# ---------------------------------------------------------------------------

class TestNegativeBalance(unittest.TestCase):
    def test_negative_balance_warning(self):
        w = []
        buy, _ = _parse_row_values(
            datetime(2023, 1, 15), "Buy", "30", "10", None, None, "ZCN", 2, w
        )
        sell, _ = _parse_row_values(
            datetime(2023, 6, 1), "Sell", "32", "20", None, None, "ZCN", 3, w
        )
        _, bal_warns = reconstruct_share_balances([buy, sell])
        self.assertTrue(any("negative" in bw.lower() for bw in bal_warns))


# ---------------------------------------------------------------------------
# Zero-share ROC skipped
# ---------------------------------------------------------------------------

class TestZeroShareROC(unittest.TestCase):
    def test_zero_balance_roc_skipped(self):
        w = []
        roc_txn, _ = _parse_row_values(
            datetime(2023, 12, 31), "ROC", "0.05", None, None, None, "VBAL", 2, w
        )
        # Running balance starts at 0 and col G is absent
        result, bal_warns = reconstruct_share_balances([roc_txn])
        self.assertEqual(len(result), 0)
        self.assertTrue(any("zero" in bw.lower() for bw in bal_warns))


# ---------------------------------------------------------------------------
# QIF date format (MM/DD/YYYY)
# ---------------------------------------------------------------------------

class TestQIFDateFormat(unittest.TestCase):
    def test_standard_format(self):
        self.assertEqual(_fmt_date(date(2025, 8, 11)), "8/11'25")
        self.assertEqual(_fmt_date(date(2025, 1,  5)), "1/ 5'25")
        self.assertEqual(_fmt_date(date(2025, 12, 30)), "12/30'25")

    def test_date_in_block(self):
        txn = {
            "normalized_action": "Buy", "trade_date": date(2025, 8, 11),
            "shares": Decimal("100"), "price_per_share": Decimal("30"),
            "total_amount": Decimal("3000"), "account_name": "TDDI",
            "security_name": "VBAL", "memo": None,
        }
        block = _build_qif_block(txn)
        # Buy settlement 2025-08-11 (Mon) → trade date 2025-08-08 (Fri)
        self.assertEqual(block[0], "D8/ 8'25")

    def test_single_digit_day_space_padded(self):
        """Single-digit day must be space-padded, not zero-padded."""
        self.assertEqual(_fmt_date(date(2025, 9, 2)), "9/ 2'25")

    def test_two_digit_day_no_space(self):
        """Two-digit day has no leading space."""
        self.assertEqual(_fmt_date(date(2025, 12, 15)), "12/15'25")

    def test_year_two_digit(self):
        """Year is always 2 digits."""
        self.assertEqual(_fmt_date(date(2026, 1, 2)), "1/ 2'26")

    def test_roc_date_not_converted(self):
        """ROC blocks use acb_date directly — no prev_trading_day conversion."""
        # ROC on Dec 30 stays Dec 30
        self.assertEqual(_fmt_date(date(2025, 12, 30)), "12/30'25")


# ---------------------------------------------------------------------------
# Amount formatting
# ---------------------------------------------------------------------------

class TestAmountFormat(unittest.TestCase):
    def test_small(self):
        self.assertEqual(_fmt_amount(Decimal("8.37")), "8.37")

    def test_thousands(self):
        self.assertEqual(_fmt_amount(Decimal("1038.48")), "1,038.48")

    def test_large(self):
        self.assertEqual(_fmt_amount(Decimal("53906.71")), "53,906.71")

    def test_negative(self):
        self.assertEqual(_fmt_amount(Decimal("-5377.27")), "-5,377.27")

    def test_two_decimals(self):
        self.assertTrue(_fmt_amount(Decimal("100.00")).endswith(".00"))


# ---------------------------------------------------------------------------
# RtrnCapX QIF block structure
# ---------------------------------------------------------------------------

class TestRtrnCapXBlock(unittest.TestCase):
    def _roc_txn(self, amount):
        return {
            "normalized_action": "RtrnCapX",
            "trade_date": date(2025, 8, 26),
            "shares": Decimal("4896"),
            "price_per_share": Decimal("0.0017"),
            "total_amount": Decimal(str(amount)),
            "account_name": "Cash Joint at WS",
            "security_name": "ISHRS S&P/TSX CDN PFD ETF",
            "memo": "ROC adjustment",
        }

    def test_no_i_line(self):
        block = _build_qif_block(self._roc_txn("8.37"))
        self.assertFalse(any(l.startswith("I") for l in block))

    def test_no_q_line(self):
        block = _build_qif_block(self._roc_txn("8.37"))
        self.assertFalse(any(l.startswith("Q") for l in block))

    def test_has_dollar_line(self):
        block = _build_qif_block(self._roc_txn("8.37"))
        self.assertTrue(any(l.startswith("$") for l in block))
        self.assertIn("$8.37", block)

    def test_has_l_line(self):
        block = _build_qif_block(self._roc_txn("8.37"))
        self.assertTrue(any("L[Cash Joint at WS]" in l for l in block))

    def test_negative_phantom(self):
        block = _build_qif_block(self._roc_txn("-5377.27"))
        self.assertIn("$-5,377.27", block)
        self.assertIn("U-5,377.27", block)

    def test_t_u_match(self):
        block = _build_qif_block(self._roc_txn("26.83"))
        t = next(l for l in block if l.startswith("T"))
        u = next(l for l in block if l.startswith("U"))
        self.assertEqual(t[1:], u[1:])


# ---------------------------------------------------------------------------
# Account resolution
# ---------------------------------------------------------------------------

class TestAccountResolution(unittest.TestCase):
    def _periods(self):
        return {
            "VBAL": [
                {"account": "TDDI", "start": date(2020,1,1), "end": date(2022,12,31)},
                {"account": "WS",   "start": date(2023,1,1), "end": None},
            ]
        }

    def _txn(self, ticker, d):
        return {"ticker": ticker, "trade_date": d,
                "source_sheet": ticker, "source_row_number": 1}

    def test_period_1(self):
        self.assertEqual(resolve_account(self._txn("VBAL", date(2021,6,1)), self._periods()), "TDDI")

    def test_period_2(self):
        self.assertEqual(resolve_account(self._txn("VBAL", date(2023,6,1)), self._periods()), "WS")

    def test_open_ended(self):
        self.assertEqual(resolve_account(self._txn("VBAL", date(2025,1,1)), self._periods()), "WS")

    def test_unmatched_returns_none(self):
        self.assertIsNone(resolve_account(self._txn("ZCN", date(2023,1,1)), self._periods()))

    def test_default_fallback(self):
        self.assertEqual(
            resolve_account(self._txn("ZCN", date(2023,1,1)), self._periods(), default_account="X"), "X"
        )

    def test_case_insensitive(self):
        txn = {"ticker": "vbal", "trade_date": date(2023,6,1),
               "source_sheet": "vbal", "source_row_number": 1}
        self.assertEqual(resolve_account(txn, self._periods()), "WS")


# ---------------------------------------------------------------------------
# Date filter
# ---------------------------------------------------------------------------

class TestDateFilter(unittest.TestCase):
    def _t(self, d):
        return {"trade_date": d, "ticker": "T", "source_row_number": 1,
                "normalized_action": "Buy"}

    def test_no_filter(self):
        self.assertEqual(len(apply_date_filter([self._t(date(2023,1,1))], None, None)), 1)

    def test_start(self):
        txns = [self._t(date(2022,12,31)), self._t(date(2023,1,1))]
        self.assertEqual(len(apply_date_filter(txns, date(2023,1,1), None)), 1)

    def test_end(self):
        txns = [self._t(date(2023,1,1)), self._t(date(2024,1,1))]
        self.assertEqual(len(apply_date_filter(txns, None, date(2023,12,31))), 1)

    def test_inclusive(self):
        txns = [self._t(date(2023,1,1)), self._t(date(2023,12,31))]
        self.assertEqual(len(apply_date_filter(txns, date(2023,1,1), date(2023,12,31))), 2)


# ---------------------------------------------------------------------------
# Multi-account scenarios
# ---------------------------------------------------------------------------

class TestMultiAccount(unittest.TestCase):
    def _txns(self):
        base = {
            "source_sheet": "VBAL", "source_row_number": 1,
            "ticker": "VBAL", "source_type": "Buy",
            "normalized_action": "Buy", "price_per_share": Decimal("30"),
            "shares": Decimal("100"), "commission": Decimal("0"),
            "derived_share_balance": Decimal("100"),
            "total_amount": Decimal("3000"), "memo": None,
            "col_g_balance": None,
        }
        t1 = dict(base, trade_date=date(2025,1,15),
                  account_name="TDW", security_name="VBAL")
        t2 = dict(base, trade_date=date(2025,8,20), source_row_number=2,
                  account_name="WS", security_name="VBAL")
        return [t1, t2]

    def test_two_accounts_two_files(self):
        groups = build_qif_records(self._txns())
        self.assertEqual(len(groups), 2)
        with tempfile.TemporaryDirectory() as tmpdir:
            files = write_qif_files(groups, Path(tmpdir),
                                    date(2025,1,1), date(2025,12,31))
            self.assertEqual(len(files), 2)
            for f in files:
                self.assertIn("!Type:Invst", f.read_text())


# ---------------------------------------------------------------------------
# QIF importer — date conversion
# ---------------------------------------------------------------------------

class TestQIFImporterDates(unittest.TestCase):
    def test_parse_quicken_date(self):
        from qif_importer import _parse_qif_date
        self.assertEqual(_parse_qif_date("8/11'25"),  date(2025, 8, 11))
        self.assertEqual(_parse_qif_date("10/ 1'25"), date(2025, 10, 1))
        self.assertEqual(_parse_qif_date("12/30'25"), date(2025, 12, 30))

    def test_parse_standard_date(self):
        from qif_importer import _parse_qif_date
        self.assertEqual(_parse_qif_date("08/11/2025"), date(2025, 8, 11))

    def test_good_friday_settlement(self):
        """Trade on Apr 17 -> settlement Apr 21 (skip Good Fri + weekend; Easter Mon not TSX holiday)."""
        self.assertEqual(next_trading_day(date(2025, 4, 17)), date(2025, 4, 21))


# ---------------------------------------------------------------------------
# QIF importer — parse_qif_file
# ---------------------------------------------------------------------------

class TestParseQIFFile(unittest.TestCase):
    def _write_qif(self, content: str) -> Path:
        with tempfile.NamedTemporaryFile(mode="w", suffix=".qif",
                                         delete=False, encoding="utf-8") as f:
            f.write(content)
            return Path(f.name)

    def test_buy_parsed(self):
        from qif_importer import parse_qif_file
        path = self._write_qif(
            "!Type:Invst\nL[My Account]\n"
            "D08/11/2025\nNBuy\nYVANGUARD BAL ETF PTFL\nI31.88\nQ100\nT3188.00\nU3188.00\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            self.assertIsNone(err)
            self.assertEqual(len(txns), 1)
            t = txns[0]
            self.assertEqual(t["action"], "Buy")
            self.assertEqual(t["trade_date"], date(2025, 8, 11))
            self.assertEqual(t["security_name"], "VANGUARD BAL ETF PTFL")
        finally:
            path.unlink()

    def test_rtrncapx_parsed(self):
        from qif_importer import parse_qif_file
        path = self._write_qif(
            "!Type:Invst\nL[My Account]\n"
            "D10/01/2025\nNRtrnCapX\nYVANGUARD BAL ETF PTFL\nU4.23\nT4.23\n"
            "L[My Account]\n$4.23\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            self.assertEqual(txns[0]["action"], "RtrnCapX")
            self.assertEqual(txns[0]["amount"], Decimal("4.23"))
            self.assertIsNone(txns[0].get("price"))   # ← add: no I line = no price
        finally:
            path.unlink()

    def test_div_skipped(self):
        from qif_importer import parse_qif_file
        path = self._write_qif(
            "!Type:Invst\nL[My Account]\n"
            "D08/29/2025\nNDiv\nYVBAL\nU100.00\nT100.00\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            self.assertEqual(len(txns), 0)
            self.assertIn("Div", skipped)
        finally:
            path.unlink()

    def test_quicken_native_date_parsed(self):
        from qif_importer import parse_qif_file
        path = self._write_qif(
            "!Type:Invst\nL[My Account]\n"
            "D8/11'25\nNBuy\nYVBAL\nI31.88\nQ100\nT3188.00\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            self.assertEqual(txns[0]["trade_date"], date(2025, 8, 11))
        finally:
            path.unlink()

    def test_buy_missing_price_and_amount_skipped(self):
        """Buy with no price, no shares, no amount must not crash — skipped cleanly."""
        from qif_importer import parse_qif_file
        # QIF has action and date but nothing to derive price/shares from
        path = self._write_qif(
            "!Type:Invst\nL[My Account]\n"
            "D08/11/2025\nNBuy\nYVANGUARD BAL ETF PTFL\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            self.assertIsNone(err)
            # Transaction is parsed from QIF (no price/shares) — import_qif_to_acb
            # is responsible for skipping it; parse_qif_file just returns what's there
            self.assertEqual(len(txns), 1)
            self.assertIsNone(txns[0].get("price"))
            self.assertIsNone(txns[0].get("shares"))
        finally:
            path.unlink()

    def test_rtrncapx_no_amount_no_price_skipped(self):
        """RtrnCapX with neither I nor T/U line has no price and no amount — skipped."""
        from qif_importer import parse_qif_file
        path = self._write_qif(
            "!Type:Invst\nL[My Account]\n"
            "D10/01/2025\nNRtrnCapX\nYVANGUARD BAL ETF PTFL\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            # parse_qif_file accepts it — import_qif_to_acb will skip it
            t = txns[0]
            self.assertIsNone(t.get("price"))
            self.assertIsNone(t.get("amount"))
        finally:
            path.unlink()

    def test_account_block_parsed(self):
        """!Account header sets the account with no junk skipped-action."""
        from qif_importer import parse_qif_file
        path = self._write_qif(
            "!Account\nNMy Account\nTInvst\n^\n"
            "!Type:Invst\nD08/11/2025\nNBuy\nYVBAL\nI31.88\nQ100\nT3188.00\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            self.assertIsNone(err)
            self.assertEqual(account, "My Account")
            self.assertEqual(len(txns), 1)
            self.assertEqual(skipped, {})
        finally:
            path.unlink()

    def test_account_block_missing_caret_recovers(self):
        """No ^ after the !Account N line: the Buy must still parse."""
        from qif_importer import parse_qif_file
        path = self._write_qif(
            "!Account\nNMy Account\n"
            "D08/11/2025\nNBuy\nYVBAL\nI31.88\nQ100\nT3188.00\n^\n"
        )
        try:
            account, txns, skipped, err = parse_qif_file(path)
            self.assertIsNone(err)
            self.assertEqual(account, "My Account")
            self.assertEqual(len(txns), 1)
            self.assertEqual(txns[0]["action"], "Buy")
        finally:
            path.unlink()


# ---------------------------------------------------------------------------
# Determinism
# ---------------------------------------------------------------------------

class TestDeterminism(unittest.TestCase):
    def test_order_independent(self):
        base = {
            "source_sheet": "VBAL", "ticker": "VBAL",
            "source_type": "Buy", "normalized_action": "Buy",
            "price_per_share": Decimal("30"), "commission": Decimal("0"),
            "derived_share_balance": Decimal("100"),
            "total_amount": Decimal("3000"), "memo": None, "col_g_balance": None,
        }
        t1 = dict(base, source_row_number=1, shares=Decimal("100"),
                  trade_date=date(2025,3,15), account_name="WS", security_name="VBAL")
        t2 = dict(base, source_row_number=2, shares=Decimal("50"),
                  trade_date=date(2025,6,1),  account_name="WS", security_name="VBAL")
        g1 = build_qif_records([t1, t2])
        g2 = build_qif_records([t2, t1])
        self.assertEqual(format_qif_dry_run(g1), format_qif_dry_run(g2))

class TestROCPriceDerivation(unittest.TestCase):

    def test_derive_4dp(self):
        """ZCN Sep 29: 26.83 / 4327 = 0.006201744 — resolves at 4dp."""
        from qif_importer import _derive_roc_price
        result = _derive_roc_price(Decimal("26.83"), Decimal("4327"))
        # Verify it reconstructs exactly
        reconstructed = (result * Decimal("4327")).quantize(Decimal("0.01"))
        self.assertEqual(reconstructed, Decimal("26.83"))
        self.assertLessEqual(len(str(result).rstrip("0").split(".")[-1]), 4)

    def test_derive_5dp(self):
        """VRE Dec 30: -429.83 / 2032.7882 = -0.21145 — resolves at 5dp."""
        from qif_importer import _derive_roc_price
        result = _derive_roc_price(Decimal("-429.83"), Decimal("2032.7882"))
        self.assertEqual(result, Decimal("-0.21145"))
        reconstructed = (result * Decimal("2032.7882")).quantize(Decimal("0.01"))
        self.assertEqual(reconstructed, Decimal("-429.83"))

    def test_derive_phantom_exact(self):
        """ZCN Dec 30 phantom: -85.05 / 4252.4966 = -0.02 exactly."""
        from qif_importer import _derive_roc_price
        result = _derive_roc_price(Decimal("-85.05"), Decimal("4252.4966"))
        self.assertEqual(result, Decimal("-0.02"))

    def test_zero_balance_returns_none(self):
        from qif_importer import _derive_roc_price
        self.assertIsNone(_derive_roc_price(Decimal("8.37"), Decimal("0")))

    def test_positive_roc(self):
        """ZCN Dec 30 regular: 26.37 / 4252.4966 = 0.006201744."""
        from qif_importer import _derive_roc_price
        result = _derive_roc_price(Decimal("26.37"), Decimal("4252.4966"))
        reconstructed = (result * Decimal("4252.4966")).quantize(Decimal("0.01"))
        self.assertEqual(reconstructed, Decimal("26.37"))

    def test_get_share_balance_reads_input_cols_not_formula_col(self):
        """
        _get_share_balance_before_row must work on a non-data_only workbook
        where col G contains formula strings, not computed values.
        """
        import openpyxl, tempfile
        from pathlib import Path
        from qif_importer import _get_share_balance_before_row

        wb = openpyxl.Workbook()
        ws = wb.active
        # Header
        ws.cell(1, 2, "Transaction")
        ws.cell(1, 4, "Shares")
        ws.cell(1, 7, "Share Balance")
        # Two Buy rows with formula in col G (simulates real workbook load)
        ws.cell(2, 2, "Buy");  ws.cell(2, 4, 100);    ws.cell(2, 7, "=ROUND(G1+D2,4)")
        ws.cell(3, 2, "Buy");  ws.cell(3, 4, 50.5);   ws.cell(3, 7, "=ROUND(G2+D3,4)")
        ws.cell(4, 2, "Sell"); ws.cell(4, 4, 20);     ws.cell(4, 7, "=ROUND(G3-D4,4)")

        # Insert before row 5 — balance should be 100 + 50.5 - 20 = 130.5
        result = _get_share_balance_before_row(ws, 5)
        self.assertIsNotNone(result, "Must not return None when col G has formula strings")
        self.assertEqual(result, Decimal("130.5"))


# ---------------------------------------------------------------------------
# Parse row values
# ---------------------------------------------------------------------------

class TestParseRowValues(unittest.TestCase):

    def _parse(self, date_val, type_val, price, shares, comm, col_g,
               ticker="VBAL", row=2):
        warnings = []
        txn, warn = _parse_row_values(
            date_val, type_val, price, shares, comm, col_g,
            ticker, row, warnings
        )
        return txn, warn, warnings

    def test_buy_row(self):
        txn, warn, _ = self._parse(datetime(2025, 1, 15), "Buy",
                                   "31.88", "100", "9.99", None)
        self.assertIsNotNone(txn)
        self.assertEqual(txn["normalized_action"], "Buy")
        # total = 31.88 * 100 + 9.99 = 3197.99
        self.assertEqual(txn["total_amount"], Decimal("3197.99"))

    def test_sell_row(self):
        txn, warn, _ = self._parse(datetime(2025, 6, 1), "Sell",
                                   "35.00", "50", "9.99", None)
        self.assertIsNotNone(txn)
        self.assertEqual(txn["normalized_action"], "Sell")
        # total = 35.00 * 50 - 9.99 = 1740.01
        self.assertEqual(txn["total_amount"], Decimal("1740.01"))

    def test_roc_positive(self):
        txn, warn, _ = self._parse(datetime(2025, 8, 26), "ROC",
                                   "0.0017", None, None, "4896")
        self.assertIsNotNone(txn)
        self.assertEqual(txn["normalized_action"], "RtrnCapX")
        self.assertEqual(txn["memo"], "ROC adjustment")
        # total_amount deferred until reconstruct_share_balances
        self.assertIsNone(txn["total_amount"])

    def test_roc_negative_is_phantom(self):
        txn, warn, _ = self._parse(datetime(2025, 12, 30), "ROC",
                                   "-0.02", None, None, "4252.4966")
        self.assertEqual(txn["memo"], "Phantom distribution")

    def test_month_abbrev_date_parsed(self):
        txn, warn, _ = self._parse("2025-Apr-01", "Buy",
                                   "31.88", "100", None, None)
        self.assertIsNotNone(txn)
        self.assertEqual(txn["trade_date"], date(2025, 4, 1))

    def test_header_row_skipped(self):
        txn, warn, _ = self._parse("Date", "Transaction", "Price", "Shares",
                                   None, None)
        self.assertIsNone(txn)
        self.assertIsNone(warn)

    def test_unsupported_type_warns(self):
        txn, warn, _ = self._parse(datetime(2025, 1, 1), "Dividend",
                                   "1.00", "100", None, None)
        self.assertIsNone(txn)
        self.assertIsNotNone(warn)
        self.assertIn("Dividend", warn)

    def test_source_traceability(self):
        txn, _, _ = self._parse(datetime(2025, 3, 1), "Buy",
                                "30", "100", None, None,
                                ticker="ZCN", row=42)
        self.assertEqual(txn["source_sheet"], "ZCN")
        self.assertEqual(txn["source_row_number"], 42)
        self.assertEqual(txn["ticker"], "ZCN")


# ---------------------------------------------------------------------------
# Sheet detection
# ---------------------------------------------------------------------------

class TestSheetDetection(unittest.TestCase):

    def test_single_sheet_detected(self):
        path = _make_xlsx([("VBAL", [
            ("2025-01-15", "Buy", 31.88, 100, 9.99),
        ])])
        try:
            r = load_workbook_transactions(path)
            self.assertIsNone(r["fatal"])
            self.assertEqual(len(r["transactions"]), 1)
        finally:
            path.unlink()

    def test_case_insensitive_fund_filter(self):
        path = _make_xlsx([("VBAL", [
            ("2025-01-15", "Buy", 31.88, 100, 9.99),
        ])])
        try:
            r = load_workbook_transactions(path, fund_filter=["vbal"])
            self.assertIsNone(r["fatal"])
            self.assertEqual(len(r["transactions"]), 1)
        finally:
            path.unlink()

    def test_mixed_case_sheet_name_normalized(self):
        path = _make_xlsx([("CASH-Vlad", [
            ("2025-01-15", "Buy", 10.00, 100, 0),
        ])])
        try:
            r = load_workbook_transactions(path)
            self.assertIsNone(r["fatal"])
            self.assertEqual(r["transactions"][0]["ticker"], "CASH-VLAD")
        finally:
            path.unlink()

    def test_readme_sheet_produces_no_transactions(self):
        path = _make_xlsx([
            ("README", [("This is documentation", None, None, None, None)]),
            ("VBAL",   [("2025-01-15", "Buy", 31.88, 100, 9.99)]),
        ])
        try:
            r = load_workbook_transactions(path)
            self.assertIsNone(r["fatal"])
            tickers = {t["ticker"] for t in r["transactions"]}
            self.assertNotIn("README", tickers)
        finally:
            path.unlink()

    def test_invalid_file_returns_fatal(self):
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
            f.write(b"not a valid xlsx file")
            bad_path = Path(f.name)
        try:
            r = load_workbook_transactions(bad_path)
            self.assertIsNotNone(r["fatal"])
        finally:
            bad_path.unlink()

    def test_month_abbrev_dates_parsed_from_real_sheet(self):
        path = _make_xlsx([("ZCN", [
            ("2025-Apr-01", "Buy",  31.00, 100, 9.99),
            ("2025-Jul-15", "Buy",  32.00,  50, 9.99),
            ("2025-Dec-30", "Sell", 35.00,  20, 9.99),
        ])])
        try:
            r = load_workbook_transactions(path)
            self.assertIsNone(r["fatal"])
            self.assertEqual(len(r["transactions"]), 3)
            dates = [t["trade_date"] for t in r["transactions"]]
            self.assertIn(date(2025, 4,  1), dates)
            self.assertIn(date(2025, 7, 15), dates)
            self.assertIn(date(2025, 12, 30), dates)
        finally:
            path.unlink()


# ---------------------------------------------------------------------------
# Share balance reconstruction
# ---------------------------------------------------------------------------

class TestShareBalanceReconstruction(unittest.TestCase):

    def _buy(self, d, shares, ticker="VBAL", row=2):
        w = []
        txn, _ = _parse_row_values(
            d, "Buy", "30", str(shares), "9.99", None, ticker, row, w
        )
        return txn

    def _sell(self, d, shares, ticker="VBAL", row=3):
        w = []
        txn, _ = _parse_row_values(
            d, "Sell", "35", str(shares), "9.99", None, ticker, row, w
        )
        return txn

    def _roc(self, d, per_unit, col_g, ticker="VBAL", row=4):
        w = []
        txn, _ = _parse_row_values(
            d, "ROC", str(per_unit), None, None, str(col_g), ticker, row, w
        )
        return txn

    def test_buy_increases_balance(self):
        txn = self._buy(datetime(2025, 1, 15), 100)
        result, _ = reconstruct_share_balances([txn])
        self.assertEqual(result[0]["derived_share_balance"], Decimal("100"))

    def test_sell_decreases_balance(self):
        b = self._buy(datetime(2025, 1, 15), 100, row=2)
        s = self._sell(datetime(2025, 6,  1),  40, row=3)
        result, _ = reconstruct_share_balances([b, s])
        sell = [t for t in result if t["normalized_action"] == "Sell"][0]
        self.assertEqual(sell["derived_share_balance"], Decimal("60"))

    def test_roc_shares_reconstructed(self):
        b = self._buy(datetime(2025, 1, 15), 100, row=2)
        r = self._roc(datetime(2025, 12, 31), "0.05", "100", row=3)
        result, _ = reconstruct_share_balances([b, r])
        roc = [t for t in result if t["normalized_action"] == "RtrnCapX"][0]
        self.assertEqual(roc["shares"], Decimal("100"))
        self.assertEqual(roc["total_amount"], Decimal("5.00"))

    def test_phantom_is_negative(self):
        b = self._buy(datetime(2025, 1, 15), 100, row=2)
        r = self._roc(datetime(2025, 12, 31), "-0.02", "100", row=3)
        result, _ = reconstruct_share_balances([b, r])
        roc = [t for t in result if t["normalized_action"] == "RtrnCapX"][0]
        self.assertEqual(roc["total_amount"], Decimal("-2.00"))

    def test_per_ticker_independence(self):
        """Balances must not bleed across tickers."""
        b1 = self._buy(datetime(2025, 1, 15), 100, ticker="VBAL", row=2)
        b2 = self._buy(datetime(2025, 1, 15), 200, ticker="ZCN",  row=2)
        r1 = self._roc(datetime(2025, 12, 31), "0.05", "100",
                       ticker="VBAL", row=3)
        r2 = self._roc(datetime(2025, 12, 31), "0.05", "200",
                       ticker="ZCN", row=3)
        result, _ = reconstruct_share_balances([b1, b2, r1, r2])
        roc_vbal = [t for t in result
                    if t["ticker"] == "VBAL" and t["normalized_action"] == "RtrnCapX"][0]
        roc_zcn  = [t for t in result
                    if t["ticker"] == "ZCN"  and t["normalized_action"] == "RtrnCapX"][0]
        self.assertEqual(roc_vbal["shares"], Decimal("100"))
        self.assertEqual(roc_zcn["shares"],  Decimal("200"))


# ---------------------------------------------------------------------------
# Security mapping
# ---------------------------------------------------------------------------

class TestSecurityMapping(unittest.TestCase):

    def _txn(self, ticker):
        return {"ticker": ticker, "trade_date": date(2025, 1, 1),
                "source_sheet": ticker, "source_row_number": 1}

    def test_mapped(self):
        sm = {"VBAL": "VANGUARD BAL ETF PTFL"}
        self.assertEqual(resolve_security(self._txn("VBAL"), sm),
                         "VANGUARD BAL ETF PTFL")

    def test_fallback_to_ticker(self):
        sm = {"ZCN": "BMO S&P TSX"}
        self.assertEqual(resolve_security(self._txn("VBAL"), sm), "VBAL")

    def test_no_map_fallback(self):
        self.assertEqual(resolve_security(self._txn("VBAL"), None), "VBAL")

    def test_case_insensitive(self):
        sm = {"VBAL": "VANGUARD BAL ETF PTFL"}
        txn = {"ticker": "vbal", "trade_date": date(2025, 1, 1),
               "source_sheet": "vbal", "source_row_number": 1}
        self.assertEqual(resolve_security(txn, sm), "VANGUARD BAL ETF PTFL")


# ---------------------------------------------------------------------------
# Account periods loader
# ---------------------------------------------------------------------------

class TestAccountPeriodsLoader(unittest.TestCase):

    def _write_json(self, data):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json",
                                         delete=False, encoding="utf-8") as f:
            json.dump(data, f)
            return Path(f.name)

    def test_valid_load(self):
        path = self._write_json({"VBAL": [
            {"account": "TDDI", "start": "2020-01-01", "end": "2022-12-31"},
            {"account": "WS",   "start": "2023-01-01"},
        ]})
        try:
            ap = load_account_periods(path)
            self.assertIn("VBAL", ap)
            self.assertEqual(len(ap["VBAL"]), 2)
        finally:
            path.unlink()

    def test_keys_uppercased(self):
        path = self._write_json({"vbal": [
            {"account": "TDDI", "start": "2020-01-01"},
        ]})
        try:
            ap = load_account_periods(path)
            self.assertIn("VBAL", ap)
            self.assertNotIn("vbal", ap)
        finally:
            path.unlink()

    def test_malformed_json_raises(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json",
                                         delete=False, encoding="utf-8") as f:
            f.write("{bad json")
            path = Path(f.name)
        try:
            with self.assertRaises(ValueError):
                load_account_periods(path)
        finally:
            path.unlink()

    def test_save_and_reload_roundtrip(self):
        original = {
            "VBAL": [
                {"account": "TDDI", "start": date(2020, 1, 1),
                 "end": date(2022, 12, 31)},
                {"account": "WS",   "start": date(2023, 1, 1), "end": None},
            ]
        }
        with tempfile.NamedTemporaryFile(suffix=".json", delete=False) as f:
            path = Path(f.name)
        try:
            save_account_periods(path, original)
            reloaded = load_account_periods(path)
            self.assertEqual(reloaded["VBAL"][0]["account"], "TDDI")
            self.assertEqual(reloaded["VBAL"][1]["start"], date(2023, 1, 1))
            self.assertIsNone(reloaded["VBAL"][1]["end"])
        finally:
            path.unlink()


# ---------------------------------------------------------------------------
# Dry run output
# ---------------------------------------------------------------------------

class TestDryRun(unittest.TestCase):

    def _groups(self):
        txn = {
            "source_sheet": "VBAL", "source_row_number": 1,
            "ticker": "VBAL", "source_type": "Buy",
            "normalized_action": "Buy",
            "trade_date": date(2025, 1, 15),
            "price_per_share": Decimal("31.88"),
            "shares": Decimal("100"),
            "commission": Decimal("9.99"),
            "derived_share_balance": Decimal("100"),
            "total_amount": Decimal("3197.99"),
            "memo": None, "col_g_balance": None,
            "account_name": "Cash Joint at WS",
            "security_name": "VANGUARD BAL ETF PTFL",
        }
        return build_qif_records([txn])

    def test_output_contains_qif_header(self):
        output = format_qif_dry_run(self._groups())
        self.assertIn("!Type:Invst", output)

    def test_no_files_written(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            _ = format_qif_dry_run(self._groups())
            files = list(Path(tmpdir).glob("*.qif"))
            self.assertEqual(len(files), 0)

    def test_contains_account_name(self):
        output = format_qif_dry_run(self._groups())
        self.assertIn("Cash Joint at WS", output)

    def test_no_cash_preamble_block(self):
        # Regression: the writer must not emit a D/NCash/L pseudo-transaction
        # — Quicken imports it as a zero-amount MiscExp. The header is a
        # zero-amount !Account block instead (verified in Quicken).
        from qif_writer import _render_qif
        groups = self._groups()
        for account, blocks in groups.items():
            text = _render_qif(account, blocks, start_date=date(2025, 1, 1))
            self.assertNotIn("\nNCash\n", text)
            self.assertTrue(text.startswith(
                "!Account\nNCash Joint at WS\nTInvst\n^\n!Type:Invst\nD"))


# ---------------------------------------------------------------------------
# Multi-account — complete to 3 tests
# ---------------------------------------------------------------------------

class TestMultiAccountFull(unittest.TestCase):
    """Supplements TestMultiAccount with the 2 missing spec tests."""

    def _base_txn(self, row, d, account):
        return {
            "source_sheet": "VBAL", "source_row_number": row,
            "ticker": "VBAL", "source_type": "Buy",
            "normalized_action": "Buy",
            "trade_date": d,
            "price_per_share": Decimal("30"),
            "shares": Decimal("100"),
            "commission": Decimal("0"),
            "derived_share_balance": Decimal("100"),
            "total_amount": Decimal("3000"),
            "memo": None, "col_g_balance": None,
            "account_name": account,
            "security_name": "VBAL",
        }

    def test_same_account_single_file(self):
        t1 = self._base_txn(1, date(2025, 1, 15), "WS")
        t2 = self._base_txn(2, date(2025, 8, 20), "WS")
        groups = build_qif_records([t1, t2])
        self.assertEqual(len(groups), 1)
        with tempfile.TemporaryDirectory() as tmpdir:
            files = write_qif_files(groups, Path(tmpdir),
                                    date(2025, 1, 1), date(2025, 12, 31))
            self.assertEqual(len(files), 1)

    def test_filename_spaces_safe(self):
        t = self._base_txn(1, date(2025, 1, 15), "Cash Joint at WS")
        groups = build_qif_records([t])
        with tempfile.TemporaryDirectory() as tmpdir:
            files = write_qif_files(groups, Path(tmpdir),
                                    date(2025, 1, 1), date(2025, 12, 31))
            self.assertEqual(len(files), 1)
            self.assertNotIn(" ", files[0].name)


# ---------------------------------------------------------------------------
# Integration tests
# ---------------------------------------------------------------------------

class TestIntegration(unittest.TestCase):

    def test_end_to_end_buy_sell_roc(self):
        """Full pipeline: load xlsx -> reconstruct -> verify ROC amount."""
        path = _make_xlsx([("VBAL", [
            ("2024-01-15", "Buy",  30.00, 200, 9.99, None, None),
            ("2024-06-01", "Sell", 35.00,  50, 9.99, None, None),
            ("2024-12-31", "ROC",  0.05,  None, None, None, 150),
        ])])
        try:
            r = load_workbook_transactions(path)
            self.assertIsNone(r["fatal"])
            txns, warns = reconstruct_share_balances(r["transactions"])
            roc = [t for t in txns if t["normalized_action"] == "RtrnCapX"]
            self.assertEqual(len(roc), 1)
            # col G = 150 shares, per-unit = 0.05 -> 7.50
            self.assertEqual(roc[0]["total_amount"], Decimal("7.50"))
        finally:
            path.unlink()

    def test_month_abbrev_rows_not_skipped(self):
        """3 ROC rows with abbreviated month dates must all be parsed."""
        path = _make_xlsx([("ZCN", [
            ("2025-Jan-15", "Buy",  30.00, 500, 9.99, None, None),
            ("2025-Apr-30", "ROC",  0.003, None, None, None, 500),
            ("2025-Jul-31", "ROC",  0.004, None, None, None, 500),
            ("2025-Dec-31", "ROC", -0.001, None, None, None, 500),
        ])])
        try:
            r = load_workbook_transactions(path)
            self.assertIsNone(r["fatal"])
            txns, _ = reconstruct_share_balances(r["transactions"])
            rocs = [t for t in txns if t["normalized_action"] == "RtrnCapX"]
            self.assertEqual(len(rocs), 3)
            dates = {t["trade_date"] for t in rocs}
            self.assertIn(date(2025, 4, 30), dates)
            self.assertIn(date(2025, 7, 31), dates)
            self.assertIn(date(2025, 12, 31), dates)
        finally:
            path.unlink()

# ---------------------------------------------------------------------------
# Regression tests for QA fixes A1-A6, B1-B2
# ---------------------------------------------------------------------------

def _make_xlsx_in(tmpdir, sheets_data):
    """Like _make_xlsx but inside tmpdir so importer backups are cleaned up."""
    import openpyxl
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet_name, rows in sheets_data:
        ws = wb.create_sheet(title=sheet_name)
        ws.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
                   "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
        for r in rows:
            ws.append(list(r) + [None] * (10 - len(r)))
    path = Path(tmpdir) / "acb.xlsx"
    wb.save(str(path))
    return path


class TestA1NonTtyExport(unittest.TestCase):
    """A1: empty mode fatals early; non-tty runs never prompt."""

    def test_mode_with_no_matches_returns_fatal_without_prompt(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("VBAL", [
                ("2025-01-15", "Buy", 31.88, 100, 9.99),
            ])])
            with mock.patch.object(sys.stdin, "isatty", return_value=False), \
                 mock.patch("builtins.input",
                            side_effect=AssertionError("must not prompt")):
                result = run_export_pipeline(
                    acb_path=acb, mode="tax-adjustments",
                    account_periods=None, security_map=None,
                )
            self.assertIn("tax-adjustments", result.get("fatal", ""))

    def test_non_tty_missing_config_returns_fatal(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("VBAL", [
                ("2025-01-15", "Buy", 31.88, 100, 9.99),
            ])])
            with mock.patch.object(sys.stdin, "isatty", return_value=False), \
                 mock.patch("builtins.input",
                            side_effect=AssertionError("must not prompt")):
                result = run_export_pipeline(
                    acb_path=acb, mode="full",
                    account_periods=None, security_map=None,
                )
            self.assertIsNotNone(result.get("fatal"))
            self.assertIn("non-interactive", result["fatal"])

    def test_non_tty_unresolved_ticker_skips_wizard(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ZCN", [
                ("2025-01-15", "Buy", 30.00, 100, 0),
            ])])
            periods = {"OTHER": [{"account": "X", "start": date(2020, 1, 1),
                                  "end": None}]}
            with mock.patch.object(sys.stdin, "isatty", return_value=False), \
                 mock.patch("builtins.input",
                            side_effect=AssertionError("must not prompt")):
                result = run_export_pipeline(
                    acb_path=acb, mode="full",
                    account_periods=dict(periods),
                    security_map={"ZCN": "ZCN"},
                )
            self.assertIsNotNone(result.get("fatal"))
            # No prompt happened (builtins.input would have raised) and
            # the pipeline fatals instead of hanging on the wizard.
            self.assertIn("resolved to an account", result["fatal"])


class TestA2ResolveDateRange(unittest.TestCase):
    """A2: --year abc and --year 0 exit(1) with a stderr message."""

    def _args(self, year):
        return argparse.Namespace(year=year, start=None, end=None)

    def test_year_abc_exits_1(self):
        err = io.StringIO()
        with contextlib.redirect_stderr(err):
            with self.assertRaises(SystemExit) as cm:
                _resolve_date_range(self._args("abc"))
        self.assertEqual(cm.exception.code, 1)
        self.assertIn("abc", err.getvalue())

    def test_year_0_exits_1(self):
        err = io.StringIO()
        with contextlib.redirect_stderr(err):
            with self.assertRaises(SystemExit) as cm:
                _resolve_date_range(self._args("0"))
        self.assertEqual(cm.exception.code, 1)

    def test_year_valid(self):
        start, end = _resolve_date_range(self._args("2025"))
        self.assertEqual((start, end), (date(2025, 1, 1), date(2025, 12, 31)))


class TestA3ExportOptionsBadYear(unittest.TestCase):
    """A3: a mistyped year warns instead of silently dropping the filter."""

    def test_invalid_year_warns_and_clears_filter(self):
        out = io.StringIO()
        with mock.patch("builtins.input", side_effect=["", "abc", "", "n"]), \
             contextlib.redirect_stdout(out):
            mode, start_date, end_date, funds, _, _ = _collect_export_options(
                dry_run=True)
        self.assertEqual(mode, "full")
        self.assertIsNone(start_date)
        self.assertIsNone(end_date)
        self.assertIn("abc", out.getvalue())


class TestA4AccountPeriodsHardening(unittest.TestCase):
    """A4: malformed entries raise ValueError, never AttributeError/TypeError."""

    def _write(self, tmpdir, obj):
        p = Path(tmpdir) / "account_periods.json"
        p.write_text(json.dumps(obj), encoding="utf-8")
        return p

    def test_non_dict_entry_raises_valueerror(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            with self.assertRaises(ValueError):
                load_account_periods(self._write(tmpdir, {"VBAL": ["TDDI"]}))

    def test_int_start_raises_valueerror(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            with self.assertRaises(ValueError):
                load_account_periods(self._write(
                    tmpdir, {"VBAL": [{"account": "X", "start": 20200101}]}))

    def test_bad_date_string_names_ticker(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            with self.assertRaises(ValueError) as cm:
                load_account_periods(self._write(
                    tmpdir, {"VBAL": [{"account": "X", "start": "2025-13-01"}]}))
            self.assertIn("VBAL", str(cm.exception))

    def test_empty_end_still_open_ended(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            ap = load_account_periods(self._write(
                tmpdir, {"VBAL": [{"account": "X", "start": "2020-01-01",
                                   "end": ""}]}))
            self.assertIsNone(ap["VBAL"][0]["end"])

    def test_end_before_start_raises_valueerror(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            with self.assertRaises(ValueError) as cm:
                load_account_periods(self._write(
                    tmpdir, {"VBAL": [{"account": "X", "start": "2024-06-01",
                                       "end": "2024-01-01"}]}))
            self.assertIn("VBAL", str(cm.exception))

    def test_single_day_period_accepted(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            ap = load_account_periods(self._write(
                tmpdir, {"VBAL": [{"account": "X", "start": "2024-06-01",
                                   "end": "2024-06-01"}]}))
            self.assertEqual(ap["VBAL"][0]["start"], date(2024, 6, 1))


class TestA5ParseCellDateHardening(unittest.TestCase):
    """A5: bad month/day cells return None instead of raising."""

    def test_unknown_month_abbrev_returns_none(self):
        self.assertIsNone(_parse_cell_date("2025-Xyz-01"))

    def test_month_13_returns_none(self):
        self.assertIsNone(_parse_cell_date("2025-13-01"))

    def test_impossible_day_returns_none(self):
        self.assertIsNone(_parse_cell_date("2025-Apr-31"))

    def test_valid_dates_unchanged(self):
        self.assertEqual(_parse_cell_date("2025-Apr-01"), date(2025, 4, 1))
        self.assertEqual(_parse_cell_date("2025-08-12"), date(2025, 8, 12))


class TestA6BuildFilenameSanitize(unittest.TestCase):
    """A6: Windows-hostile chars are replaced; old outputs unchanged."""

    def test_colon_replaced(self):
        name = _build_filename("Cash: Joint", date(2025, 1, 1), date(2025, 12, 31))
        self.assertNotIn(":", name)
        self.assertEqual(name, "Cash-_Joint_20250101_20251231.qif")

    def test_spaces_and_slash_unchanged(self):
        self.assertEqual(
            _build_filename("Cash Joint at WS", date(2025, 1, 1), date(2025, 12, 31)),
            "Cash_Joint_at_WS_20250101_20251231.qif")
        self.assertEqual(
            _build_filename("A/B", date(2025, 1, 1), date(2025, 12, 31)),
            "A-B_20250101_20251231.qif")

    def test_empty_falls_back_to_account(self):
        self.assertTrue(
            _build_filename("", date(2025, 1, 1), date(2025, 12, 31)
                            ).startswith("account_"))
        self.assertTrue(
            _build_filename(".", date(2025, 1, 1), date(2025, 12, 31)
                            ).startswith("account_"))


class TestB1DuplicateCounters(unittest.TestCase):
    """B1: re-importing an existing Buy reports Imported 0 / Skipped 1."""

    def _workbook_with_buy(self, tmpdir):
        return _make_xlsx_in(tmpdir, [("VBAL", [
            ("2025-Aug-12", "Buy", 31.88, 100, 0,
             '=IF(B2="Sell",1,0)', "=10", "=1", "=1", "=1"),
        ])])

    def _qif(self, tmpdir):
        p = Path(tmpdir) / "t.qif"
        p.write_text(
            "!Type:Invst\nD08/11/2025\nNBuy\nYVANGUARD BAL ETF PTFL\n"
            "I31.88\nQ100\nT3188.00\nU3188.00\n^\n", encoding="utf-8")
        return p

    def test_second_import_reports_zero_imported(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = self._workbook_with_buy(tmpdir)
            qif = self._qif(tmpdir)
            smap = {"VBAL": "VANGUARD BAL ETF PTFL"}
            second = import_qif_to_acb(qif, acb, smap, mode="buys-sells")
            self.assertEqual(second["imported"], 0)
            self.assertEqual(second["skipped"], 1)
            self.assertEqual(second.get("sheets_written", {}), {})

    def test_genuine_new_buy_still_counts_one(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = self._workbook_with_buy(tmpdir)
            p = Path(tmpdir) / "n.qif"
            p.write_text(
                "!Type:Invst\nD08/11/2025\nNBuy\nYVANGUARD BAL ETF PTFL\n"
                "I35.00\nQ50\nT1750.00\nU1750.00\n^\n", encoding="utf-8")
            r = import_qif_to_acb(p, acb, {"VBAL": "VANGUARD BAL ETF PTFL"},
                                  mode="buys-sells")
            self.assertEqual(r["imported"], 1)
            self.assertEqual(r.get("sheets_written"), {"VBAL": 1})


class TestB2DryRunNegativeBalance(unittest.TestCase):
    """B2: dry-run shows price=None on negative balance, like the write path."""

    def test_negative_balance_shows_no_price(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("VBAL", [
                ("2025-Jan-15", "Buy", 30, 10, 0, "=1", "=1", "=1", "=1", "=1"),
                ("2025-Jun-01", "Sell", 32, 20, 0, "=1", "=1", "=1", "=1", "=1"),
            ])])
            p = Path(tmpdir) / "r.qif"
            p.write_text(
                "!Type:Invst\nD10/01/2025\nNRtrnCapX\nYVANGUARD BAL ETF PTFL\n"
                "U4.23\nT4.23\nL[X]\n$4.23\n^\n", encoding="utf-8")
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                import_qif_to_acb(p, acb, {"VBAL": "VANGUARD BAL ETF PTFL"},
                                  mode="tax-adjustments", dry_run=True)
            self.assertIn("price=None", out.getvalue())


# ---------------------------------------------------------------------------
# Task 3b/3c: tracked template files load; sample QIF parses
# ---------------------------------------------------------------------------

class TestTemplateFilesLoad(unittest.TestCase):
    """The _template JSON files must satisfy the config loaders."""

    def test_account_periods_template_loads(self):
        ap = load_account_periods(
            Path(__file__).parent / "account_periods_template.json")
        self.assertIn("VBAL", ap)
        self.assertIn("ZCN", ap)
        self.assertEqual(len(ap["ZCN"]), 2)
        self.assertIsNone(ap["ZCN"][-1]["end"])  # last period open-ended

    def test_security_map_template_loads(self):
        sm = load_security_map(
            Path(__file__).parent / "security_map_template.json")
        self.assertGreater(len(sm), 0)
        self.assertTrue(all(k == k.upper() for k in sm))


class TestSampleQIF(unittest.TestCase):
    """tests/data/sample.qif: 2 Buys (one Memo DRIP) + RtrnCapX importable;
    Div/ShrsIn/ReinvDiv skipped."""

    def test_sample_parses(self):
        p = Path(__file__).parent / "tests" / "data" / "sample.qif"
        self.assertTrue(p.exists(), "tests/data/sample.qif missing")
        account, txns, skipped, err = parse_qif_file(p)
        self.assertIsNone(err)
        self.assertEqual(sorted(t["action"] for t in txns),
                         ["Buy", "Buy", "RtrnCapX"])
        self.assertIn("Div", skipped)
        self.assertIn("ShrsIn", skipped)
        buy = next(t for t in txns if t["action"] == "Buy"
                   and t.get("trade_date") == date(2026, 8, 15))
        roc = next(t for t in txns if t["action"] == "RtrnCapX")
        self.assertEqual(roc["amount"], Decimal("12.34"))
        drip = next(t for t in txns if t.get("memo") == "DRIP")
        self.assertEqual(drip["action"], "Buy")
        self.assertEqual(drip["trade_date"], date(2026, 10, 7))
        self.assertEqual(drip["price"], Decimal("13.81"))
        self.assertEqual(drip["shares"], Decimal("23"))
        self.assertEqual(drip["amount"], Decimal("317.63"))


# ---------------------------------------------------------------------------
# Task 5a: fatal "could not be resolved" carries the skip warnings
# ---------------------------------------------------------------------------

class TestFatalCarriesWarnings(unittest.TestCase):
    def test_unresolved_fatal_includes_skip_warnings(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ZCN", [
                ("2025-01-15", "Buy", 30.00, 100, 0),
            ])])
            periods = {"OTHER": [{"account": "X", "start": date(2020, 1, 1),
                                   "end": None}]}
            with mock.patch.object(sys.stdin, "isatty", return_value=False), \
                 mock.patch("builtins.input",
                            side_effect=AssertionError("must not prompt")):
                result = run_export_pipeline(
                    acb_path=acb, mode="full",
                    account_periods=dict(periods),
                    security_map={"ZCN": "ZCN"},
                )
        self.assertIsNotNone(result.get("fatal"))
        self.assertTrue(any("no account for ZCN" in w
                            for w in result.get("warnings", [])))


# ---------------------------------------------------------------------------
# Task 5b: end-to-end round trip with fake data only
# ---------------------------------------------------------------------------

class TestRoundTripFakeData(unittest.TestCase):
    """Buy + regular/phantom ROC (same date, col G set) + Sell; cutover mid-data.

    Sign finding (read from parsers._parse_row_values,
    reconstruct_share_balances, qif_writer._build_qif_block — not assumed):
    regular ROC (per-unit > 0) exports a POSITIVE T/U amount (+2.00);
    phantom ROC (per-unit < 0) exports a NEGATIVE T/U amount (-1.00).
    """

    def _workbook(self, tmpdir):
        return _make_xlsx_in(tmpdir, [("ABC", [
            ("2025-Jan-15", "Buy", 20.00, 200, 0),
            ("2025-Jun-30", "ROC", 0.01, None, None, None, 200),
            ("2025-Jun-30", "ROC", -0.005, None, None, None, 200),
            ("2025-Sep-15", "Sell", 22.00, 50, 0),
        ])])

    def _periods(self):
        return {"ABC": [
            {"account": "Brokerage A", "start": date(2020, 1, 1),
             "end": date(2025, 6, 30)},
            {"account": "Brokerage B", "start": date(2025, 7, 1),
             "end": None},
        ]}

    def test_export_import_round_trip(self):
        import shutil
        smap = {"ABC": "Example Balanced Fund"}
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = self._workbook(tmpdir)
            outdir = Path(tmpdir) / "out"
            result = run_export_pipeline(
                acb_path=acb, mode="full", output_dir=str(outdir),
                account_periods=self._periods(), security_map=smap)
            self.assertIsNone(result.get("fatal"))
            files = sorted(outdir.glob("*.qif"))
            self.assertEqual(len(files), 2)  # cutover splits the accounts
            text = "\n".join(f.read_text(encoding="utf-8") for f in files)
            # Regular ROC: +0.01 * 200 = +2.00 ; phantom: -0.005 * 200 = -1.00
            self.assertIn("T2.00", text)
            self.assertIn("U2.00", text)
            self.assertIn("T-1.00", text)
            self.assertIn("U-1.00", text)

            # Fresh copy without the ROC rows, then import both QIF files.
            acb2 = Path(tmpdir) / "acb2.xlsx"
            shutil.copy(str(acb), str(acb2))
            import openpyxl
            wb = openpyxl.load_workbook(str(acb2))
            ws = wb["ABC"]
            roc_rows = [r for r in range(2, ws.max_row + 1)
                        if ws.cell(r, 2).value == "ROC"]
            for r in sorted(roc_rows, reverse=True):
                ws.delete_rows(r)
            wb.save(str(acb2))

            imported, skipped = 0, 0
            for f in files:
                r = import_qif_to_acb(f, acb2, smap, mode="full")
                self.assertIsNone(r.get("fatal"))
                imported += r["imported"]
                skipped += r["skipped"]
            # Buy + Sell dup-skip; the two ROCs insert with derived prices.
            self.assertEqual(imported, 2)

            wb = openpyxl.load_workbook(str(acb2), data_only=True)
            ws = wb["ABC"]
            prices = [ws.cell(r, 3).value for r in range(2, ws.max_row + 1)
                      if ws.cell(r, 2).value == "ROC"]
            self.assertEqual(len(prices), 2)
            self.assertEqual(sorted(round(float(v), 6) for v in prices),
                             [-0.005, 0.01])

            # Second import of both files: everything is a duplicate.
            imported2 = 0
            for f in files:
                r = import_qif_to_acb(f, acb2, smap, mode="full")
                imported2 += r["imported"]
            self.assertEqual(imported2, 0)


# ---------------------------------------------------------------------------
# Task 5c: dry-run counts are labelled "before duplicate filtering"
# ---------------------------------------------------------------------------

class TestDryRunLabel(unittest.TestCase):
    def test_dry_run_header_mentions_no_dedup(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("VBAL", [
                ("2025-Jan-15", "Buy", 30, 10, 0, "=1", "=1", "=1", "=1", "=1"),
            ])])
            p = Path(tmpdir) / "b.qif"
            p.write_text(
                "!Type:Invst\nD01/15/2025\nNBuy\nYEXAMPLE FUND\n"
                "I30.00\nQ10\nT300.00\n^\n", encoding="utf-8")
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                import_qif_to_acb(p, acb, {"VBAL": "EXAMPLE FUND"},
                                  dry_run=True)
            self.assertIn("before duplicate filtering", out.getvalue())


# ---------------------------------------------------------------------------
# Memo-DRIP (ex-ReinvDiv): parse, import dates, column K, modes, duplicates, export
# ---------------------------------------------------------------------------

class TestParseMemoDrip(unittest.TestCase):
    def _write_qif(self, content):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".qif",
                                         delete=False, encoding="utf-8") as f:
            f.write(content)
            return Path(f.name)

    def test_buy_with_drip_memo_keeps_memo(self):
        path = self._write_qif(
            "!Type:Invst\nD10/ 7'26\nNBuy\nYEXAMPLE FUND\n"
            "I13.81\nQ23\nU317.63\nT317.63\nMDRIP\n^\n")
        try:
            _, txns, skipped, err = parse_qif_file(path)
            self.assertIsNone(err)
            self.assertEqual(len(txns), 1)
            t = txns[0]
            self.assertEqual(t["action"], "Buy")
            self.assertEqual(t["trade_date"], date(2026, 10, 7))
            self.assertEqual(t["price"], Decimal("13.81"))
            self.assertEqual(t["shares"], Decimal("23"))
            self.assertEqual(t["amount"], Decimal("317.63"))
            self.assertEqual(t.get("memo"), "DRIP")
        finally:
            path.unlink()

    def test_reinvdiv_skipped_again(self):
        path = self._write_qif(
            "!Type:Invst\nD10/ 7'26\nNReinvDiv\nYEXAMPLE FUND\n"
            "I13.81\nQ23\nU317.63\nT317.63\n^\n")
        try:
            _, txns, skipped, err = parse_qif_file(path)
            self.assertIsNone(err)
            self.assertEqual(txns, [])
            self.assertIn("ReinvDiv", skipped)
        finally:
            path.unlink()

    def test_other_reinvest_actions_stay_skipped(self):
        path = self._write_qif(
            "!Type:Invst\n"
            "D10/ 7'26\nNReinvLg\nYEXAMPLE FUND\nU1.00\n^\n"
            "D10/ 7'26\nNReinvSh\nYEXAMPLE FUND\nU1.00\n^\n"
            "D10/ 7'26\nNReinvInt\nYEXAMPLE FUND\nU1.00\n^\n")
        try:
            _, txns, skipped, err = parse_qif_file(path)
            self.assertIsNone(err)
            self.assertEqual(txns, [])
            for a in ("ReinvLg", "ReinvSh", "ReinvInt"):
                self.assertIn(a, skipped)
        finally:
            path.unlink()


class TestImportDatesMemoDrip(unittest.TestCase):
    """Buy Mon->T+1; memo-DRIP Buy keeps date (even Sat); other memos inert;
    Sell->T+1; ROC as-is."""

    def _run(self, tmpdir, qif_text, mode="full"):
        acb = _make_xlsx_in(tmpdir, [("ABC", [
            ("2025-Aug-11", "Buy", 20.00, 200, 0),
        ])])
        p = Path(tmpdir) / "t.qif"
        p.write_text(qif_text, encoding="utf-8")
        return import_qif_to_acb(p, acb, {"ABC": "Example Balanced Fund"},
                                 mode=mode, dry_run=True)

    def test_buy_monday_shifts_to_tuesday(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = self._run(tmpdir,
                "!Type:Invst\nD08/11/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\n^\n")
            rows = r["rows_by_sheet"]["ABC"]
            self.assertEqual(rows[0]["acb_date"], date(2025, 8, 12))
            self.assertFalse(rows[0].get("drip"))

    def test_memo_drip_saturday_keeps_date(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = self._run(tmpdir,
                "!Type:Invst\nD08/09/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMDRIP\n^\n")
            rows = r["rows_by_sheet"]["ABC"]
            self.assertEqual(rows[0]["acb_date"], date(2025, 8, 9))
            self.assertTrue(rows[0].get("drip"))

    def test_other_memo_is_inert(self):
        # e.g. transfer memos must never trigger drip handling.
        with tempfile.TemporaryDirectory() as tmpdir:
            r = self._run(tmpdir,
                "!Type:Invst\nD08/11/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMXfr From: Brokerage B\n^\n")
            rows = r["rows_by_sheet"]["ABC"]
            self.assertEqual(rows[0]["acb_date"], date(2025, 8, 12))
            self.assertFalse(rows[0].get("drip"))

    def test_drip_memo_variants_all_count(self):
        # "DRIP", "Drip", "drip", "Drip VRE" — anything beginning with
        # drip (case-insensitive) is a reinvestment.
        for memo in ("DRIP", "Drip", "drip", "Drip VRE", "  drip  "):
            with tempfile.TemporaryDirectory() as tmpdir:
                r = self._run(tmpdir,
                    "!Type:Invst\nD08/09/2025\nNBuy\nYExample Balanced Fund\n"
                    "I20.00\nQ10\nT200.00\nM%s\n^\n" % memo)
                rows = r["rows_by_sheet"]["ABC"]
                self.assertEqual(rows[0]["acb_date"], date(2025, 8, 9),
                                 msg="memo %r" % memo)
                self.assertTrue(rows[0].get("drip"), msg="memo %r" % memo)

    def test_drip_substring_elsewhere_is_inert(self):
        # "drip" not at the start (e.g. "NODRIP") is not a reinvestment.
        with tempfile.TemporaryDirectory() as tmpdir:
            r = self._run(tmpdir,
                "!Type:Invst\nD08/11/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMNODRIP note\n^\n")
            rows = r["rows_by_sheet"]["ABC"]
            self.assertEqual(rows[0]["acb_date"], date(2025, 8, 12))
            self.assertFalse(rows[0].get("drip"))

    def test_sell_with_drip_memo_still_shifts(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = self._run(tmpdir,
                "!Type:Invst\nD08/15/2025\nNSell\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMDRIP\n^\n")
            rows = r["rows_by_sheet"]["ABC"]
            self.assertEqual(rows[0]["acb_date"], date(2025, 8, 18))
            self.assertFalse(rows[0].get("drip"))

    def test_sell_friday_shifts_to_monday(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = self._run(tmpdir,
                "!Type:Invst\nD08/15/2025\nNSell\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\n^\n")
            rows = r["rows_by_sheet"]["ABC"]
            self.assertEqual(rows[0]["acb_date"], date(2025, 8, 18))

    def test_rtrncapx_unchanged(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = self._run(tmpdir,
                "!Type:Invst\nD08/14/2025\nNRtrnCapX\nYExample Balanced Fund\n"
                "U4.23\nT4.23\nL[X]\n$4.23\n^\n")
            rows = r["rows_by_sheet"]["ABC"]
            self.assertEqual(rows[0]["acb_date"], date(2025, 8, 14))


class TestDripColumnK(unittest.TestCase):
    def test_k_written_and_header_added(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Aug-11", "Buy", 20.00, 200, 0),
            ])])
            p = Path(tmpdir) / "d.qif"
            p.write_text(
                "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMDRIP\n^\n", encoding="utf-8")
            r = import_qif_to_acb(p, acb, {"ABC": "Example Balanced Fund"})
            self.assertIsNone(r.get("fatal"))
            self.assertEqual(r["imported"], 1)
            wb = openpyxl.load_workbook(str(acb))
            ws = wb["ABC"]
            self.assertEqual(ws.cell(1, 11).value, "Note")
            drip_rows = [i for i in range(2, ws.max_row + 1)
                         if ws.cell(i, 11).value == "DRIP"]
            self.assertEqual(len(drip_rows), 1)
            # The DRIP row is a Buy at the unshifted QIF date.
            self.assertEqual(ws.cell(drip_rows[0], 2).value, "Buy")

    def test_existing_k1_preserved(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Aug-11", "Buy", 20.00, 200, 0),
            ])])
            wb = openpyxl.load_workbook(str(acb))
            wb["ABC"].cell(1, 11, "MyNote")
            wb.save(str(acb))
            p = Path(tmpdir) / "d.qif"
            p.write_text(
                "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMDRIP\n^\n", encoding="utf-8")
            r = import_qif_to_acb(p, acb, {"ABC": "Example Balanced Fund"})
            self.assertIsNone(r.get("fatal"))
            wb = openpyxl.load_workbook(str(acb))
            self.assertEqual(wb["ABC"].cell(1, 11).value, "MyNote")


class TestMemoDripModes(unittest.TestCase):
    def _qif(self, tmpdir):
        p = Path(tmpdir) / "d.qif"
        p.write_text(
            "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
            "I20.00\nQ10\nT200.00\nMDRIP\n^\n", encoding="utf-8")
        return p

    def _acb(self, tmpdir):
        return _make_xlsx_in(tmpdir, [("ABC", [
            ("2025-Aug-11", "Buy", 20.00, 200, 0),
        ])])

    def test_tax_adjustments_excludes_drip_buy(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(self._qif(tmpdir), self._acb(tmpdir),
                                  {"ABC": "Example Balanced Fund"},
                                  mode="tax-adjustments", dry_run=True)
            self.assertEqual(r.get("rows_by_sheet", {}), {})
            self.assertEqual(r["skipped"], 1)

    def test_buys_sells_includes_drip_buy(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(self._qif(tmpdir), self._acb(tmpdir),
                                  {"ABC": "Example Balanced Fund"},
                                  mode="buys-sells", dry_run=True)
            self.assertIn("ABC", r["rows_by_sheet"])

    def test_full_includes_drip_buy(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(self._qif(tmpdir), self._acb(tmpdir),
                                  {"ABC": "Example Balanced Fund"},
                                  mode="full", dry_run=True)
            self.assertIn("ABC", r["rows_by_sheet"])


class TestMemoDripDuplicates(unittest.TestCase):
    def test_second_import_reports_zero(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Aug-11", "Buy", 20.00, 200, 0),
            ])])
            p = Path(tmpdir) / "d.qif"
            p.write_text(
                "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMDRIP\n^\n", encoding="utf-8")
            smap = {"ABC": "Example Balanced Fund"}
            first = import_qif_to_acb(p, acb, smap)
            self.assertEqual(first["imported"], 1)
            second = import_qif_to_acb(p, acb, smap)
            self.assertEqual(second["imported"], 0)
            self.assertEqual(second["skipped"], 1)
            self.assertEqual(second.get("sheets_written", {}), {})


class TestDryRunDripLabel(unittest.TestCase):
    def test_dry_run_shows_unshifted_date_and_drip(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Aug-11", "Buy", 20.00, 200, 0),
            ])])
            p = Path(tmpdir) / "d.qif"
            p.write_text(
                "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\nMDRIP\n^\n", encoding="utf-8")
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                import_qif_to_acb(p, acb, {"ABC": "Example Balanced Fund"},
                                  dry_run=True)
            text = out.getvalue()
            self.assertIn("2025-08-12", text)
            self.assertIn("DRIP", text)


class TestParseRowDripFlag(unittest.TestCase):
    def _parse(self, type_val, col_k):
        warnings = []
        txn, _ = _parse_row_values(
            datetime(2025, 8, 12), type_val, "20.00", "10", None, None,
            "ABC", 2, warnings, col_k)
        return txn, warnings

    def test_buy_with_drip_sets_flag(self):
        txn, _ = self._parse("Buy", "DRIP")
        self.assertTrue(txn["drip"])

    def test_buy_with_lowercase_drip_sets_flag(self):
        txn, _ = self._parse("Buy", "drip")
        self.assertTrue(txn["drip"])

    def test_buy_without_k_has_no_flag(self):
        txn, _ = self._parse("Buy", None)
        self.assertFalse(txn["drip"])

    def test_sell_with_drip_ignored_silently(self):
        txn, warnings = self._parse("Sell", "DRIP")
        self.assertFalse(txn["drip"])
        self.assertFalse(any("DRIP" in w for w in warnings))

    def test_roc_with_drip_ignored_silently(self):
        txn, warnings = self._parse("ROC", "DRIP")
        self.assertFalse(txn["drip"])
        self.assertFalse(any("DRIP" in w for w in warnings))


class TestExportDrip(unittest.TestCase):
    def _txn(self, action, trade_date, drip=None, shares="10", price="20.00"):
        t = {
            "source_sheet": "ABC", "source_row_number": 2, "ticker": "ABC",
            "source_type": action, "normalized_action": action,
            "trade_date": trade_date,
            "price_per_share": Decimal(price), "shares": Decimal(shares),
            "commission": Decimal("0"), "derived_share_balance": Decimal("10"),
            "total_amount": Decimal("200.00"), "memo": None,
            "col_g_balance": None,
            "account_name": "Brokerage A", "security_name": "Example Fund",
        }
        if drip is not None:
            t["drip"] = drip
        return t

    def test_drip_buy_exports_nbuy_unshifted_with_memo(self):
        block = _build_qif_block(self._txn("Buy", date(2025, 8, 12), drip=True))
        self.assertEqual(block[0], "D8/12'25")
        self.assertEqual(block[1], "NBuy")
        self.assertIn("MDRIP", block)

    def test_normal_buy_has_no_memo_line(self):
        block = _build_qif_block(self._txn("Buy", date(2025, 8, 12)))
        self.assertFalse(any(l.startswith("M") for l in block))

    def test_normal_buy_still_shifts_back(self):
        block = _build_qif_block(self._txn("Buy", date(2025, 8, 12)))
        self.assertEqual(block[0], "D8/11'25")
        self.assertEqual(block[1], "NBuy")

    def test_sell_with_k_unaffected(self):
        block = _build_qif_block(self._txn("Sell", date(2025, 8, 12),
                                           drip=True))
        self.assertEqual(block[0], "D8/11'25")
        self.assertEqual(block[1], "NSell")


class TestDripRoundTrip(unittest.TestCase):
    """Manual Buy + DRIP Buy on the same settlement date: export, import
    into a fresh copy, dates exact for each, K preserved, re-import clean."""

    def test_round_trip(self):
        import shutil
        smap = {"ABC": "Example Balanced Fund"}
        periods = {"ABC": [{"account": "Brokerage A",
                            "start": date(2020, 1, 1), "end": None}]}
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Aug-12", "Buy", 20.00, 100, 0),
                ("2025-Aug-12", "Buy", 30.33, 5, 0, None, None, None, None,
                 None, "DRIP"),
            ])])
            outdir = Path(tmpdir) / "out"
            result = run_export_pipeline(
                acb_path=acb, mode="full", output_dir=str(outdir),
                account_periods=periods, security_map=smap)
            self.assertIsNone(result.get("fatal"))
            files = sorted(outdir.glob("*.qif"))
            self.assertEqual(len(files), 1)
            text = files[0].read_text(encoding="utf-8")
            # Manual Buy settles Tue 8/12 -> trade Mon 8/11, no memo;
            # DRIP Buy stays 8/12 as NBuy with a Memo DRIP line.
            self.assertIn("D8/11'25\nNBuy", text)
            self.assertIn("D8/12'25\nNBuy", text)
            self.assertIn("MDRIP", text)

            # Fresh copy without data rows, then import.
            acb2 = Path(tmpdir) / "acb2.xlsx"
            shutil.copy(str(acb), str(acb2))
            import openpyxl
            wb = openpyxl.load_workbook(str(acb2))
            ws = wb["ABC"]
            ws.delete_rows(2, 2)
            wb.save(str(acb2))

            r1 = import_qif_to_acb(files[0], acb2, smap, mode="full")
            self.assertIsNone(r1.get("fatal"))
            self.assertEqual(r1["imported"], 2)
            wb = openpyxl.load_workbook(str(acb2), data_only=True)
            ws = wb["ABC"]
            got = {}
            for i in range(2, ws.max_row + 1):
                got[float(ws.cell(i, 3).value)] = (
                    ws.cell(i, 1).value, ws.cell(i, 11).value)
            # Manual Buy back at settlement 8/12 with no K; DRIP at 8/12 flagged.
            self.assertEqual(got[20.0][0], "2025-Aug-12")
            self.assertIsNone(got[20.0][1])
            self.assertEqual(got[30.33][0], "2025-Aug-12")
            self.assertEqual(got[30.33][1], "DRIP")
            self.assertEqual(ws.cell(1, 11).value, "Note")

            r2 = import_qif_to_acb(files[0], acb2, smap, mode="full")
            self.assertEqual(r2["imported"], 0)


class TestMissingMarkerWarning(unittest.TestCase):
    """A drip import matching an unmarked sheet row warns (and still skips)."""

    def _drip_qif(self, tmpdir):
        p = Path(tmpdir) / "d.qif"
        p.write_text(
            "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
            "I20.00\nQ10\nT200.00\nMDRIP\n^\n", encoding="utf-8")
        return p

    def test_drip_matching_unmarked_row_warns_and_skips(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Aug-12", "Buy", 20.00, 10, 0),
            ])])
            r = import_qif_to_acb(self._drip_qif(tmpdir), acb,
                                  {"ABC": "Example Balanced Fund"})
            self.assertIsNone(r.get("fatal"))
            self.assertEqual(r["imported"], 0)
            self.assertEqual(r["skipped"], 1)
            self.assertEqual(r.get("sheets_written", {}), {})
            self.assertTrue(any("without DRIP marker" in w
                                for w in r.get("warnings", [])))

    def test_drip_matching_marked_row_plain_dup(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Aug-12", "Buy", 20.00, 10, 0, None, None, None, None,
                 None, "DRIP"),
            ])])
            r = import_qif_to_acb(self._drip_qif(tmpdir), acb,
                                  {"ABC": "Example Balanced Fund"})
            self.assertEqual(r["imported"], 0)
            self.assertTrue(any("SKIP-DUP" in w
                                for w in r.get("warnings", [])))
            self.assertFalse(any("without DRIP marker" in w
                                 for w in r.get("warnings", [])))


class TestAccountValidation(unittest.TestCase):
    """QIF file account must match account_periods for the trade date."""

    def _periods(self):
        return {"ABC": [
            {"account": "Old Broker", "start": date(2020, 1, 1),
             "end": date(2025, 6, 30)},
            {"account": "New Broker", "start": date(2025, 7, 1),
             "end": None},
        ]}

    def _qif(self, tmpdir, header=True, account="New Broker",
             trade="08/12/2025"):
        lines = ["!Type:Invst"]
        if header:
            lines += ["D8/10'26", "NCash", "L[%s]" % account, "^"]
        lines += ["D%s" % trade, "NBuy", "YExample Balanced Fund",
                  "I20.00", "Q10", "T200.00", "^"]
        p = Path(tmpdir) / "a.qif"
        p.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return p

    def _acb(self, tmpdir):
        return _make_xlsx_in(tmpdir, [("ABC", [
            ("2025-Jan-15", "Buy", 20.00, 100, 0),
        ])])

    def test_cash_preamble_captures_account(self):
        from qif_importer import parse_qif_file
        with tempfile.TemporaryDirectory() as tmpdir:
            account, txns, skipped, err = parse_qif_file(
                self._qif(tmpdir))
            self.assertIsNone(err)
            self.assertEqual(account, "New Broker")
            self.assertEqual(len(txns), 1)
            self.assertEqual(skipped.get("Cash"), 1)

    def test_rtrncapx_L_does_not_overwrite_account(self):
        from qif_importer import parse_qif_file
        with tempfile.NamedTemporaryFile(mode="w", suffix=".qif",
                                         delete=False, encoding="utf-8") as f:
            f.write("!Type:Invst\nL[File Acct]\n"
                    "D10/01/2025\nNRtrnCapX\nYExample Balanced Fund\n"
                    "U4.23\nT4.23\nL[Other]\n$4.23\n^\n")
            p = Path(f.name)
        try:
            account, txns, skipped, err = parse_qif_file(p)
            self.assertEqual(account, "File Acct")
        finally:
            p.unlink()

    def test_matching_account_inserts(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(self._qif(tmpdir), self._acb(tmpdir),
                                  {"ABC": "Example Balanced Fund"},
                                  account_periods=self._periods())
            self.assertIsNone(r.get("fatal"))
            self.assertEqual(r["imported"], 1)
            self.assertEqual(r["sheets_written"], {"ABC": 1})
            self.assertFalse(any("QIF account" in w
                                 for w in r.get("warnings", [])))

    def test_wrong_account_skips(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(
                self._qif(tmpdir, account="Other Broker"),
                self._acb(tmpdir), {"ABC": "Example Balanced Fund"},
                account_periods=self._periods())
            self.assertEqual(r["imported"], 0)
            self.assertEqual(r["skipped"], 1)
            self.assertTrue(any("Other Broker" in w and "New Broker" in w
                                for w in r.get("warnings", [])))
            self.assertIn("account validation", r.get("fatal", ""))

    def test_stale_period_account_skips(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(
                self._qif(tmpdir, trade="01/15/2025"),
                self._acb(tmpdir), {"ABC": "Example Balanced Fund"},
                account_periods=self._periods())
            self.assertEqual(r["imported"], 0)
            self.assertTrue(any("Old Broker" in w
                                for w in r.get("warnings", [])))

    def test_no_account_header_warns_but_imports(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(self._qif(tmpdir, header=False),
                                  self._acb(tmpdir),
                                  {"ABC": "Example Balanced Fund"},
                                  account_periods=self._periods())
            self.assertIsNone(r.get("fatal"))
            self.assertEqual(r["imported"], 1)
            self.assertTrue(any("No account name" in w
                                for w in r.get("warnings", [])))

    def test_no_periods_no_validation(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            r = import_qif_to_acb(self._qif(tmpdir), self._acb(tmpdir),
                                  {"ABC": "Example Balanced Fund"})
            self.assertIsNone(r.get("fatal"))
            self.assertEqual(r["imported"], 1)
            self.assertFalse(any("account" in w.lower()
                                 for w in r.get("warnings", [])))


class TestMissingColGAggregation(unittest.TestCase):
    """Missing col-G cache warns once per ticker, not once per ROC row."""

    def _txns(self):
        return [
            {"ticker": "ABC", "trade_date": date(2024, 1, 1),
             "source_row_number": 2, "normalized_action": "Buy",
             "shares": Decimal("100"), "price_per_share": Decimal("20"),
             "col_g_balance": None},
            {"ticker": "ABC", "trade_date": date(2024, 2, 1),
             "source_row_number": 3, "normalized_action": "RtrnCapX",
             "shares": None, "price_per_share": Decimal("0.50"),
             "col_g_balance": None},
            {"ticker": "ABC", "trade_date": date(2024, 3, 1),
             "source_row_number": 4, "normalized_action": "RtrnCapX",
             "shares": None, "price_per_share": Decimal("0.50"),
             "col_g_balance": None},
            {"ticker": "XYZ", "trade_date": date(2024, 2, 1),
             "source_row_number": 2, "normalized_action": "RtrnCapX",
             "shares": None, "price_per_share": Decimal("0.50"),
             "col_g_balance": Decimal("50")},
        ]

    def test_one_warning_per_ticker_with_count(self):
        out, warns = reconstruct_share_balances(self._txns())
        g_warns = [w for w in warns if "no cached col G" in w]
        self.assertEqual(len(g_warns), 1)
        self.assertIn("ABC", g_warns[0])
        self.assertIn("2 ROC rows", g_warns[0])
        # Fallback math unchanged: 100 shares x 0.50.
        rocs = [t for t in out if t["normalized_action"] == "RtrnCapX"
                and t["ticker"] == "ABC"]
        self.assertEqual(len(rocs), 2)
        self.assertTrue(all(t["total_amount"] == Decimal("50.00")
                            for t in rocs))

    def test_singular_row_wording(self):
        txns = [t for t in self._txns()
                if not (t["ticker"] == "ABC"
                        and t["source_row_number"] == 4)]
        _, warns = reconstruct_share_balances(txns)
        g_warns = [w for w in warns if "no cached col G" in w]
        self.assertEqual(len(g_warns), 1)
        self.assertIn("1 ROC row has", g_warns[0])


class TestUnknownModeFailFast(unittest.TestCase):
    """Unknown mode fails fast instead of silently meaning full."""

    def test_filter_by_mode_raises_valueerror(self):
        from qimpexp import _filter_by_mode
        with self.assertRaises(ValueError) as cm:
            _filter_by_mode([], "ful")
        self.assertIn("ful", str(cm.exception))

    def test_import_unknown_mode_returns_fatal(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            p = Path(tmpdir) / "u.qif"
            p.write_text(
                "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\n^\n", encoding="utf-8")
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Jan-15", "Buy", 20.00, 100, 0),
            ])])
            r = import_qif_to_acb(p, acb, {"ABC": "Example Balanced Fund"},
                                  mode="ful")
            self.assertIn("ful", r.get("fatal", ""))
            self.assertEqual(r["imported"], 0)


class TestWorkbookSaveSafety(unittest.TestCase):
    """Atomic save, pre-flight lock check, and rollback on save failure."""

    def _qif(self, tmpdir):
        p = Path(tmpdir) / "s.qif"
        p.write_text(
            "!Type:Invst\nD08/12/2025\nNBuy\nYExample Balanced Fund\n"
            "I20.00\nQ10\nT200.00\n^\n", encoding="utf-8")
        return p

    def _acb(self, tmpdir):
        return _make_xlsx_in(tmpdir, [("ABC", [
            ("2025-Jan-15", "Buy", 20.00, 100, 0),
        ])])

    def test_save_failure_preserves_original_and_reports_backup(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmpdir:
            qif = self._qif(tmpdir)
            acb = self._acb(tmpdir)
            original = acb.read_bytes()
            with mock.patch.object(
                    openpyxl.workbook.workbook.Workbook, "save",
                    side_effect=OSError("disk full")):
                r = import_qif_to_acb(qif, acb, {"ABC": "Example Balanced Fund"})
            self.assertIn("Cannot save workbook", r.get("fatal", ""))
            self.assertEqual(r["imported"], 0)
            self.assertEqual(acb.read_bytes(), original)
            self.assertIn("backup_path", r)
            self.assertTrue(Path(r["backup_path"]).exists())
            self.assertTrue(any(r["backup_path"] in w for w in r["warnings"]))
            self.assertEqual(list(Path(tmpdir).glob("*.tmp.xlsx")), [])
            wb = openpyxl.load_workbook(str(acb))
            try:
                self.assertEqual(wb["ABC"].max_row, 2)
            finally:
                wb.close()

    def test_lock_file_aborts_before_writing(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            qif = self._qif(tmpdir)
            acb = self._acb(tmpdir)
            lock = acb.with_name("~$" + acb.name)
            lock.write_text("", encoding="utf-8")
            original = acb.read_bytes()
            r = import_qif_to_acb(qif, acb, {"ABC": "Example Balanced Fund"})
            self.assertIn("open in Excel", r.get("fatal", ""))
            self.assertEqual(r["imported"], 0)
            self.assertEqual(acb.read_bytes(), original)
            self.assertEqual(list(Path(tmpdir).glob("*backup*")), [])
            self.assertEqual(list(Path(tmpdir).glob("*.tmp.xlsx")), [])


class TestWizardReResolveNoDuplication(unittest.TestCase):
    """A-1: re-resolve loop only appends previously unresolved transactions."""

    def test_wizard_does_not_duplicate_already_resolved_rows(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2024-Dec-15", "Buy", 20.00, 100, 0),
                ("2025-Jan-15", "Buy", 21.00, 100, 0),
            ])])
            periods = {"ABC": [
                {"account": "Acct A", "start": date(2025, 1, 1), "end": None}
            ]}
            new_periods = {"ABC": [
                {"account": "Acct A", "start": date(2024, 1, 1), "end": None}
            ]}
            outdir = Path(tmpdir) / "out"
            with mock.patch.object(sys.stdin, "isatty", return_value=True), \
                 mock.patch("builtins.input", return_value="y"), \
                 mock.patch("qimpexp.interactive_account_setup",
                            return_value=new_periods):
                result = run_export_pipeline(
                    acb_path=acb, mode="full", output_dir=str(outdir),
                    account_periods=periods,
                    security_map={"ABC": "Example Balanced Fund"},
                )
            self.assertIsNone(result.get("fatal"))
            self.assertEqual(len(result["resolved"]), 2)
            files = sorted(outdir.glob("*.qif"))
            self.assertEqual(len(files), 1)
            text = files[0].read_text(encoding="utf-8")
            self.assertEqual(text.count("NBuy"), 2)


class TestMixedPeriodSkipWarning(unittest.TestCase):
    """A-2: every unresolved transaction gets a SKIP warning."""

    def test_mixed_period_skipped_row_warns(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2024-Dec-15", "Buy", 20.00, 100, 0),
                ("2025-Jan-15", "Buy", 21.00, 100, 0),
            ])])
            periods = {"ABC": [
                {"account": "Acct A", "start": date(2025, 1, 1), "end": None}
            ]}
            with mock.patch.object(sys.stdin, "isatty", return_value=False), \
                 mock.patch("builtins.input",
                            side_effect=AssertionError("must not prompt")):
                result = run_export_pipeline(
                    acb_path=acb, mode="full", output_dir=tmpdir,
                    account_periods=periods,
                    security_map={"ABC": "Example Balanced Fund"},
                )
            self.assertIsNone(result.get("fatal"))
            self.assertEqual(result["skipped"], 1)
            self.assertTrue(any("2024-12-15" in w and "[SKIP]" in w
                                for w in result.get("warnings", [])))


class TestCommissionRoundTrip(unittest.TestCase):
    """A-6/C-3: commission survives Buy/Sell export and import."""

    def test_buy_sell_commission_round_trip(self):
        import openpyxl
        smap = {"ABC": "Example Balanced Fund"}
        periods = {"ABC": [
            {"account": "Acct A", "start": date(2020, 1, 1), "end": None}
        ]}
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Jan-15", "Buy", 25.00, 100, 9.99),
                ("2025-Jun-16", "Sell", 30.00, 50, 9.99),
            ])])
            outdir = Path(tmpdir) / "out"
            result = run_export_pipeline(
                acb_path=acb, mode="full", output_dir=str(outdir),
                account_periods=periods, security_map=smap)
            self.assertIsNone(result.get("fatal"))
            files = sorted(outdir.glob("*.qif"))
            self.assertEqual(len(files), 1)
            text = files[0].read_text(encoding="utf-8")
            self.assertEqual(text.count("O9.99"), 2)
            _, txns, _, err = parse_qif_file(files[0])
            self.assertIsNone(err)
            comms = [t.get("commission") for t in txns
                     if t["action"] in ("Buy", "Sell")]
            self.assertEqual(comms, [Decimal("9.99"), Decimal("9.99")])

            sub = Path(tmpdir) / "in"
            sub.mkdir()
            acb2 = _make_xlsx_in(sub, [("ABC", [])])
            res = import_qif_to_acb(files[0], acb2, smap, mode="full")
            self.assertIsNone(res.get("fatal"))
            self.assertEqual(res["imported"], 2)
            wb = openpyxl.load_workbook(str(acb2))
            try:
                ws = wb["ABC"]
                vals = [ws.cell(r, 5).value
                        for r in range(2, ws.max_row + 1)]
            finally:
                wb.close()
            self.assertEqual(len(vals), 2)
            for v in vals:
                self.assertAlmostEqual(float(v), 9.99, places=2)


class TestInvalidSheetLayout(unittest.TestCase):
    """A-8: unexpected row-1 headers abort before inserting."""

    def test_invalid_header_layout_rejected(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = Path(tmpdir) / "bad.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "ABC"
            ws.append(["When", "Action", "Price / Share", "Shares"])
            ws.append(["2025-Jan-15", "Buy", 20.00, 100])
            wb.save(str(acb))
            original = acb.read_bytes()

            qif = Path(tmpdir) / "b.qif"
            qif.write_text(
                "!Type:Invst\nD01/15/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ100\nT2000.00\n^\n", encoding="utf-8")
            r = import_qif_to_acb(qif, acb, {"ABC": "Example Balanced Fund"})
            self.assertIn("layout", r.get("fatal", "").lower())
            self.assertEqual(r["imported"], 0)
            self.assertEqual(acb.read_bytes(), original)


class TestSerialDateDedup(unittest.TestCase):
    """B-2: Excel numeric date serials participate in duplicate detection."""

    def test_excel_serial_date_dedup(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = Path(tmpdir) / "serial.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "ABC"
            ws.append(["Date", "Transaction", "Price / Share", "Shares",
                       "Commission", "Capital Gains", "Share Balance",
                       "ACB Change", "ACB", "ACB / Share"])
            serial = (date(2025, 1, 15) - date(1899, 12, 30)).days
            ws.append([serial, "Buy", 20.00, 100, 0])
            wb.save(str(acb))

            qif = Path(tmpdir) / "serial.qif"
            qif.write_text(
                "!Type:Invst\nD01/15/2025\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ100\nT2000.00\nMDRIP\n^\n", encoding="utf-8")
            r = import_qif_to_acb(qif, acb, {"ABC": "Example Balanced Fund"})
            self.assertIsNone(r.get("fatal"))
            self.assertEqual(r["imported"], 0)
            self.assertEqual(r["skipped"], 1)
            self.assertTrue(any("already in sheet" in w
                                for w in r.get("warnings", [])))
            wb2 = openpyxl.load_workbook(str(acb))
            try:
                self.assertEqual(wb2["ABC"].max_row, 2)
            finally:
                wb2.close()


class TestNonNumericShareWarning(unittest.TestCase):
    """B-3: non-numeric col-D share cell warns and blocks ROC derivation."""

    def test_non_numeric_share_cell_warns(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as tmpdir:
            acb = _make_xlsx_in(tmpdir, [("ABC", [
                ("2025-Jan-15", "Buy", 20.00, "bad shares", 0),
            ])])
            qif = Path(tmpdir) / "roc.qif"
            qif.write_text(
                "!Type:Invst\nD02/03/2025\nNRtrnCapX\n"
                "YExample Balanced Fund\nU10.00\nT10.00\n^\n",
                encoding="utf-8")
            r = import_qif_to_acb(qif, acb, {"ABC": "Example Balanced Fund"})
            self.assertIsNone(r.get("fatal"))
            self.assertEqual(r["imported"], 0)
            self.assertTrue(any("non-numeric" in w
                                for w in r.get("warnings", [])))
            self.assertTrue(any("cannot derive per-unit price" in w
                                for w in r.get("warnings", [])))
            wb = openpyxl.load_workbook(str(acb))
            try:
                self.assertEqual(wb["ABC"].max_row, 2)
            finally:
                wb.close()


class TestInvalidQifDate(unittest.TestCase):
    """C-1: impossible QIF dates never raise; dropped and warned."""

    def test_invalid_qif_date_dropped_and_warned(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            qif = Path(tmpdir) / "bad.qif"
            qif.write_text(
                "!Type:Invst\nD25/01/2024\nNBuy\nYExample Balanced Fund\n"
                "I20.00\nQ10\nT200.00\n^\n", encoding="utf-8")
            acb = _make_xlsx_in(tmpdir, [("ABC", [])])
            account, txns, skipped, err = parse_qif_file(qif)
            self.assertIsNone(err)
            self.assertEqual(txns, [])
            self.assertEqual(skipped.get("BAD-DATE"), 1)
            r = import_qif_to_acb(qif, acb, {"ABC": "Example Balanced Fund"})
            self.assertEqual(r["imported"], 0)
            self.assertIn("No importable transactions", r.get("fatal", ""))
            self.assertTrue(any("dropped" in w
                                for w in r.get("warnings", [])))


if __name__ == "__main__":
    unittest.main()
