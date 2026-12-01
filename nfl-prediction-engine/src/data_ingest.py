"""Data ingestion layer — pulls schedules and results via nfl_data_py (nflverse)."""

from __future__ import annotations

import nfl_data_py as nfl
import pandas as pd

TRAIN_SEASONS = [2023, 2024, 2025, 2026]

REQUIRED_COLS = {
    "game_id", "season", "week", "game_type", "gameday",
    "home_team", "away_team", "home_score", "away_score", "spread_line",
}


def get_season_schedule(seasons: list[int]) -> pd.DataFrame:
    """Return the schedule/results table for the given seasons.

    Rows include kickoff info; scores are null for future games.
    """
    df = nfl.import_schedules(seasons)
    _validate(df)
    return df


def get_completed_games(seasons: list[int] | None = None) -> pd.DataFrame:
    """Return only finished games (both scores present)."""
    seasons = seasons or TRAIN_SEASONS
    df = get_season_schedule(seasons)
    done = df.dropna(subset=["home_score", "away_score"])
    return done.sort_values(["season", "week", "gameday"]).reset_index(drop=True)


def get_upcoming_games(season: int, week: int) -> pd.DataFrame:
    """Return the slate for a given season/week, excluding finished games."""
    df = get_season_schedule([season])
    slate = df[(df["week"] == week) & (df["home_score"].isna())]
    return slate.sort_values("gameday").reset_index(drop=True)


def _validate(df: pd.DataFrame) -> None:
    """Fail loudly if the upstream schema drifts."""
    missing = REQUIRED_COLS - set(df.columns)
    if missing:
        raise ValueError(f"nflverse schema drift — missing columns: {sorted(missing)}")
    if df.empty:
        raise ValueError("Empty schedule dataframe returned")
    if df["game_id"].isna().any():
        raise ValueError("Null game_id values in schedule data")