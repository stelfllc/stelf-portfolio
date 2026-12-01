# NFL Prediction Engine

Automated NFL game prediction pipeline — weekly picks, self-graded accuracy ledger.

![CI](https://github.com/stelfllc/nfl-prediction-engine/actions/workflows/ci.yml/badge.svg)

Data: [nflverse](https://github.com/nflverse) via `nfl_data_py`. In active development — see roadmap below.

## Roadmap
- [x] Data ingestion + validation (nflverse)
- [ ] Elo power-rating engine with 3-season backtest
- [ ] Feature layer (form, consistency, rest, market blend)
- [ ] Weekly picks generator + automated grading ledger
- [ ] FastAPI service + dashboard
- [ ] GitHub Actions: automated weekly picks + self-grading