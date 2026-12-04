import unittest
from datetime import datetime, date, time
from pathlib import Path

from match_videos_to_ecrf import (
    CrfRecord,
    VideoRecord,
    _time_outside_window,
    match_day,
    match_records,
)


def make_crf(subject_id: str, session: str, start_dt: datetime, end_dt: datetime, operator: str | None = None, site: str | None = None, window_source: str = "measurement"):
    return CrfRecord(
        path=Path(f"CRF_{subject_id}.xlsx"),
        subject_id=subject_id,
        session=session,
        screen_date=start_dt.date(),
        screen_time=start_dt.time(),
        window_start=start_dt,
        window_end=end_dt,
        window_source=window_source,
        operator=operator,
        site=site,
    )


def make_video(dt: datetime):
    return VideoRecord(path=Path(f"video_{dt:%Y%m%d_%H%M}.mp4"), dt_local=dt, dt_source="test")


class MatchVideosTest(unittest.TestCase):
    def test_clean_in_window_match(self):
        crf = make_crf("001", "1", datetime(2026, 7, 5, 10, 0), datetime(2026, 7, 5, 10, 30))
        video = make_video(datetime(2026, 7, 5, 10, 15))
        results = match_day([crf], [video], bracket_tolerance_min=5)
        self.assertEqual(len(results), 1)
        self.assertEqual(results[0]["confidence"], "HIGH")

    def test_ambiguous_overlapping_windows(self):
        crf_a = make_crf("A", "1", datetime(2026, 7, 5, 10, 0), datetime(2026, 7, 5, 10, 30))
        crf_b = make_crf("B", "1", datetime(2026, 7, 5, 10, 20), datetime(2026, 7, 5, 10, 50))
        video = make_video(datetime(2026, 7, 5, 10, 25))
        results = match_day([crf_a, crf_b], [video], bracket_tolerance_min=5)
        self.assertEqual(len(results), 2)
        self.assertTrue(any(r["confidence"] == "REVIEW" and "AMBIGUOUS plausible subjects" in r["note"] for r in results))
        self.assertTrue(any(r["note"].startswith("UNMATCHED_CRF_COUNT_MISMATCH") for r in results))

    def test_missing_post_bp_fallback_window(self):
        crf = make_crf("002", "1", datetime(2026, 7, 5, 10, 0), datetime(2026, 7, 5, 10, 15), window_source="fallback_post_bp")
        video = make_video(datetime(2026, 7, 5, 10, 14))
        results = match_day([crf], [video], bracket_tolerance_min=5)
        self.assertEqual(results[0]["confidence"], "HIGH")

    def test_date_mismatch_never_matches(self):
        crf = make_crf("003", "1", datetime(2026, 7, 5, 10, 0), datetime(2026, 7, 5, 10, 30))
        video = make_video(datetime(2026, 7, 6, 10, 15))
        results = match_records([crf], [video], bracket_tolerance_min=5)
        self.assertEqual(len(results), 2)
        self.assertEqual(results[0]["confidence"], "REVIEW")
        self.assertEqual(results[1]["confidence"], "REVIEW")

    def test_match_day_rejects_date_mismatch(self):
        crf = make_crf("006", "1", datetime(2026, 7, 5, 10, 0), datetime(2026, 7, 5, 10, 30))
        video = make_video(datetime(2026, 7, 6, 10, 15))
        results = match_day([crf], [video], bracket_tolerance_min=5)
        self.assertEqual(len(results), 2)
        self.assertTrue(all(r["confidence"] == "REVIEW" for r in results))

    def test_more_crfs_than_videos_and_vice_versa(self):
        crf1 = make_crf("004", "1", datetime(2026, 7, 5, 9, 0), datetime(2026, 7, 5, 9, 30))
        crf2 = make_crf("005", "1", datetime(2026, 7, 5, 10, 0), datetime(2026, 7, 5, 10, 30))
        video = make_video(datetime(2026, 7, 5, 10, 15))
        results = match_day([crf1, crf2], [video], bracket_tolerance_min=5)
        self.assertEqual(sum(1 for r in results if r["note"] == "UNMATCHED_CRF_COUNT_MISMATCH"), 1)
        self.assertEqual(sum(1 for r in results if r["note"] == "UNMATCHED_VIDEO_COUNT_MISMATCH"), 0)

        results = match_day([crf1], [video, make_video(datetime(2026, 7, 5, 10, 45))], bracket_tolerance_min=5)
        self.assertEqual(sum(1 for r in results if r["note"] == "UNMATCHED_VIDEO_COUNT_MISMATCH"), 1)


if __name__ == "__main__":
    unittest.main()
