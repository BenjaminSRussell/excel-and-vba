//! Rust port of the Excel/VBA calculation logic in `src/modules/`.
//!
//! Phase 1 ports the FIFO production-to-demand matcher (`MatchProductionToDemand.bas`).

pub mod fifo;

pub use fifo::{
    match_production_to_demand, Demand, DemandOutcome, MatchError, MatchResult, Production,
    ProductionOutcome, ReportRow,
};
