"""Sanity tests against live nflverse data (Phase 1 verification)."""

import pytest

from src.data_ingest import (
    get_completed_games,
    get_season_schedule,
    get_upcoming_games,
    _validate,
)

SEASON = 2026


def test_schedule_2026_exists_and_valid():
    df = get_season_schedule([SEASON])
    assert not df.empty
    _validate(df)  # raises on schema drift


def test_completed_games_have_scores():
    done = get_completed_games([SEASON])
    assert len(done) > 100  # by late season, easily over 100 finished games
    assert (done["home_score"] >= 0).all()
    assert (done["away_score"] >= 0).all()


def test_upcoming_games_is_clean_slate():
    # Week 18 (or any late week) — just checks the filter logic works:
    # no row returned should have a final score.
    slate = get_upcoming_games(SEASON, 18)
    assert slate["home_score"].isna().all()


def test_schema_guard_catches_drift():
    import pandas as pd
    with pytest.raises(ValueError):
        _validate(pd.DataFrame(columns=["game_id"]))  # missing required cols