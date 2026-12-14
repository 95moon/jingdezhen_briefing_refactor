import tempfile
import unittest
from pathlib import Path

import official_report_cache as facade


_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")


def _make_official(path: Path, payload: bytes = b"payload") -> None:
    path.write_bytes(_SIGNATURE + payload)


def _validator(path: Path) -> bool:
    return facade.is_official_xls(path) and path.stat().st_size > 8


class OfficialReportCacheFacadeTests(unittest.TestCase):
    def test_facade_exports_cache_implementation_functions(self) -> None:
        from data_sources.air_quality import official_report_cache as implementation

        self.assertIs(facade.acquire_official_report, implementation.acquire_official_report)
        self.assertIs(facade.get_cached_official_report, implementation.get_cached_official_report)
        self.assertIs(facade.register_official_report, implementation.register_official_report)
        self.assertIs(facade.is_official_xls, implementation.is_official_xls)

    def test_exact_cache_hit_does_not_call_downloader(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "source.xls"
            destination = root / "run" / "report.xls"
            _make_official(source)
            query = {"report": "dust", "date": "2026-08-01"}
            facade.register_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="dust",
                query=query,
                source_path=source,
                validator=_validator,
                origin="test",
            )
            calls: list[str] = []

            def forbidden(_destination: Path) -> Path:
                calls.append("download")
                raise AssertionError("cache hit attempted download")

            _, audit = facade.acquire_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="dust",
                query=query,
                destination=destination,
                validator=_validator,
                downloader=forbidden,
            )
            self.assertEqual(audit["status"], "reused_long_term_cache")
            self.assertEqual(calls, [])
            self.assertEqual(destination.read_bytes(), source.read_bytes())

    def test_invalid_cached_file_is_reported_as_missing(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "source.xls"
            _make_official(source)
            query = {"report": "dust", "date": "2026-08-01"}
            entry = facade.register_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="dust",
                query=query,
                source_path=source,
                validator=_validator,
                origin="test",
            )
            Path(entry["cached_file"]).write_bytes(b"not-an-xls")
            with self.assertRaises(facade.OfficialReportCacheError):
                facade.get_cached_official_report(
                    index_path=root / "index.json",
                    category="dust",
                    query=query,
                    validator=_validator,
                )


if __name__ == "__main__":
    unittest.main()
