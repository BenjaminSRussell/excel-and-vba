//! FIFO allocation of production lots to demand rows.
//!
//! Port of `MatchProductionToDemand` in `src/modules/MatchProductionToDemand.bas`.
//!
//! Behaviour kept from the VBA:
//! - Demand is processed in ascending due-date order and production in ascending
//!   completion-date order (FIFO).
//! - A production lot may only fill demand due on or after its completion date.
//! - A lot is spread across demand rows until its quantity is used up.
//! - A demand row is reported as matched only once its quantity is fully met.
//!   Partial fills still appear in the report.
//! - Demand that an earlier run already matched is skipped.
//! - Each lot's leftover quantity is returned as its remaining quantity.
//!
//! Deliberate difference: the VBA `Sort` call is not guaranteed stable, while this
//! port uses a stable sort, so rows with the same date keep their input order.

use chrono::NaiveDate;
use thiserror::Error;

/// One demand row (the `Demand` sheet).
#[derive(Debug, Clone, PartialEq)]
pub struct Demand {
    pub id: String,
    pub quantity: f64,
    pub due_date: NaiveDate,
    /// Production IDs recorded by an earlier run. Non-empty means the row is
    /// already matched and will be skipped (VBA: column D is not blank).
    pub existing_matches: Vec<String>,
}

/// One production lot (the `Production` sheet).
#[derive(Debug, Clone, PartialEq)]
pub struct Production {
    pub id: String,
    pub quantity: f64,
    pub completion_date: NaiveDate,
}

/// One line of the reconciliation report.
#[derive(Debug, Clone, PartialEq)]
pub struct ReportRow {
    pub demand_id: String,
    pub demand_quantity: f64,
    pub fulfillment_quantity: f64,
    pub production_id: String,
    pub production_quantity: f64,
}

/// Final state of one demand row after matching.
#[derive(Debug, Clone, PartialEq)]
pub struct DemandOutcome {
    pub id: String,
    pub quantity: f64,
    pub due_date: NaiveDate,
    /// Quantity still unmet after matching.
    pub unmet_quantity: f64,
    /// Production IDs that contributed, in allocation order.
    pub matched_production_ids: Vec<String>,
    /// True only when the demand is fully met (the VBA highlight/column-D condition).
    pub fully_matched: bool,
}

/// Final state of one production lot after matching.
#[derive(Debug, Clone, PartialEq)]
pub struct ProductionOutcome {
    pub id: String,
    pub quantity: f64,
    pub completion_date: NaiveDate,
    pub remaining_quantity: f64,
}

/// Everything the VBA writes back to the workbook, as plain data.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct MatchResult {
    pub report: Vec<ReportRow>,
    /// Demand rows in due-date (FIFO) order.
    pub demand: Vec<DemandOutcome>,
    /// Production lots in completion-date (FIFO) order.
    pub production: Vec<ProductionOutcome>,
}

#[derive(Debug, Error, PartialEq, Eq)]
pub enum MatchError {
    #[error("no demand rows to match")]
    NoDemand,
    #[error("no production rows to match")]
    NoProduction,
}

/// Allocate production lots to demand in FIFO order.
pub fn match_production_to_demand(
    demand: &[Demand],
    production: &[Production],
) -> Result<MatchResult, MatchError> {
    if demand.is_empty() {
        return Err(MatchError::NoDemand);
    }
    if production.is_empty() {
        return Err(MatchError::NoProduction);
    }

    let mut demand_rows: Vec<DemandOutcome> = demand
        .iter()
        .map(|d| {
            let matched = !d.existing_matches.is_empty();
            DemandOutcome {
                id: d.id.clone(),
                quantity: d.quantity,
                due_date: d.due_date,
                unmet_quantity: if matched { 0.0 } else { d.quantity },
                matched_production_ids: d.existing_matches.clone(),
                fully_matched: matched,
            }
        })
        .collect();
    demand_rows.sort_by_key(|d| d.due_date);

    let mut production_rows: Vec<ProductionOutcome> = production
        .iter()
        .map(|p| ProductionOutcome {
            id: p.id.clone(),
            quantity: p.quantity,
            completion_date: p.completion_date,
            remaining_quantity: p.quantity,
        })
        .collect();
    production_rows.sort_by_key(|p| p.completion_date);

    let mut report = Vec::new();

    for lot in production_rows.iter_mut() {
        let mut lot_remaining = lot.quantity;

        for d in demand_rows.iter_mut() {
            if lot_remaining <= 0.0 {
                break;
            }
            if d.unmet_quantity > 0.0 && lot.completion_date <= d.due_date {
                let fulfillment = lot_remaining.min(d.unmet_quantity);
                d.unmet_quantity -= fulfillment;
                lot_remaining -= fulfillment;
                d.matched_production_ids.push(lot.id.clone());

                report.push(ReportRow {
                    demand_id: d.id.clone(),
                    demand_quantity: d.quantity,
                    fulfillment_quantity: fulfillment,
                    production_id: lot.id.clone(),
                    production_quantity: lot.quantity,
                });

                if d.unmet_quantity <= 0.0 {
                    d.fully_matched = true;
                }
            }
        }

        lot.remaining_quantity = lot_remaining;
    }

    Ok(MatchResult {
        report,
        demand: demand_rows,
        production: production_rows,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn date(y: i32, m: u32, d: u32) -> NaiveDate {
        NaiveDate::from_ymd_opt(y, m, d).expect("valid test date")
    }

    fn dem(id: &str, qty: f64, due: NaiveDate) -> Demand {
        Demand {
            id: id.to_string(),
            quantity: qty,
            due_date: due,
            existing_matches: Vec::new(),
        }
    }

    fn prod(id: &str, qty: f64, done: NaiveDate) -> Production {
        Production {
            id: id.to_string(),
            quantity: qty,
            completion_date: done,
        }
    }

    fn demand_by_id<'a>(r: &'a MatchResult, id: &str) -> &'a DemandOutcome {
        r.demand
            .iter()
            .find(|d| d.id == id)
            .expect("demand row present")
    }

    fn production_by_id<'a>(r: &'a MatchResult, id: &str) -> &'a ProductionOutcome {
        r.production
            .iter()
            .find(|p| p.id == id)
            .expect("production row present")
    }

    #[test]
    fn empty_demand_is_an_error() {
        let err = match_production_to_demand(&[], &[prod("P1", 5.0, date(2026, 1, 1))]);
        assert_eq!(err, Err(MatchError::NoDemand));
    }

    #[test]
    fn empty_production_is_an_error() {
        let err = match_production_to_demand(&[dem("D1", 5.0, date(2026, 2, 1))], &[]);
        assert_eq!(err, Err(MatchError::NoProduction));
    }

    #[test]
    fn single_lot_fully_covers_single_demand() {
        let r = match_production_to_demand(
            &[dem("D1", 10.0, date(2026, 3, 1))],
            &[prod("P1", 10.0, date(2026, 2, 1))],
        )
        .unwrap();

        assert_eq!(r.report.len(), 1);
        assert_eq!(r.report[0].demand_id, "D1");
        assert_eq!(r.report[0].fulfillment_quantity, 10.0);
        assert_eq!(r.report[0].demand_quantity, 10.0);
        assert_eq!(r.report[0].production_quantity, 10.0);

        let d = demand_by_id(&r, "D1");
        assert!(d.fully_matched);
        assert_eq!(d.unmet_quantity, 0.0);
        assert_eq!(d.matched_production_ids, vec!["P1"]);

        assert_eq!(production_by_id(&r, "P1").remaining_quantity, 0.0);
    }

    #[test]
    fn demand_is_served_in_due_date_order_not_input_order() {
        // Only 5 units are available. The earlier due date must get them.
        let r = match_production_to_demand(
            &[
                dem("LATE", 5.0, date(2026, 6, 1)),
                dem("EARLY", 5.0, date(2026, 4, 1)),
            ],
            &[prod("P1", 5.0, date(2026, 1, 1))],
        )
        .unwrap();

        assert_eq!(r.report.len(), 1);
        assert_eq!(r.report[0].demand_id, "EARLY");
        assert!(demand_by_id(&r, "EARLY").fully_matched);
        assert_eq!(demand_by_id(&r, "LATE").unmet_quantity, 5.0);
        assert!(!demand_by_id(&r, "LATE").fully_matched);
    }

    #[test]
    fn one_lot_splits_across_two_demands() {
        let r = match_production_to_demand(
            &[
                dem("D1", 4.0, date(2026, 3, 1)),
                dem("D2", 10.0, date(2026, 3, 15)),
            ],
            &[prod("P1", 10.0, date(2026, 2, 1))],
        )
        .unwrap();

        assert_eq!(r.report.len(), 2);
        assert_eq!(r.report[0].fulfillment_quantity, 4.0);
        assert_eq!(r.report[1].demand_id, "D2");
        assert_eq!(r.report[1].fulfillment_quantity, 6.0);
        // Report carries the lot's full quantity on every line, as the VBA does.
        assert_eq!(r.report[1].production_quantity, 10.0);

        assert!(demand_by_id(&r, "D1").fully_matched);
        let d2 = demand_by_id(&r, "D2");
        assert!(!d2.fully_matched, "partial fill must not be marked matched");
        assert_eq!(d2.unmet_quantity, 4.0);
        assert_eq!(d2.matched_production_ids, vec!["P1"]);
        assert_eq!(production_by_id(&r, "P1").remaining_quantity, 0.0);
    }

    #[test]
    fn lot_completing_after_due_date_is_not_allocated() {
        let r = match_production_to_demand(
            &[dem("D1", 5.0, date(2026, 3, 1))],
            &[prod("P1", 5.0, date(2026, 3, 2))],
        )
        .unwrap();

        assert!(r.report.is_empty());
        let d = demand_by_id(&r, "D1");
        assert_eq!(d.unmet_quantity, 5.0);
        assert!(!d.fully_matched);
        assert_eq!(production_by_id(&r, "P1").remaining_quantity, 5.0);
    }

    #[test]
    fn completion_on_due_date_is_allocated() {
        let r = match_production_to_demand(
            &[dem("D1", 5.0, date(2026, 3, 1))],
            &[prod("P1", 5.0, date(2026, 3, 1))],
        )
        .unwrap();
        assert_eq!(r.report.len(), 1);
        assert!(demand_by_id(&r, "D1").fully_matched);
    }

    #[test]
    fn already_matched_demand_is_skipped() {
        let mut d1 = dem("D1", 5.0, date(2026, 3, 1));
        d1.existing_matches = vec!["OLD".to_string()];

        let r = match_production_to_demand(
            &[d1, dem("D2", 5.0, date(2026, 4, 1))],
            &[prod("P1", 5.0, date(2026, 2, 1))],
        )
        .unwrap();

        assert_eq!(r.report.len(), 1);
        assert_eq!(r.report[0].demand_id, "D2");
        let d1 = demand_by_id(&r, "D1");
        assert!(d1.fully_matched);
        assert_eq!(d1.matched_production_ids, vec!["OLD"]);
    }

    #[test]
    fn several_lots_fill_one_demand_in_completion_order() {
        let r = match_production_to_demand(
            &[dem("D1", 9.0, date(2026, 6, 1))],
            &[
                prod("P2", 4.0, date(2026, 2, 10)),
                prod("P1", 3.0, date(2026, 2, 1)),
                prod("P3", 10.0, date(2026, 2, 20)),
            ],
        )
        .unwrap();

        let d = demand_by_id(&r, "D1");
        assert!(d.fully_matched);
        assert_eq!(d.matched_production_ids, vec!["P1", "P2", "P3"]);

        // P1 (3) and P2 (4) used in full. P3 contributes 2 and keeps 8.
        assert_eq!(production_by_id(&r, "P1").remaining_quantity, 0.0);
        assert_eq!(production_by_id(&r, "P2").remaining_quantity, 0.0);
        assert_eq!(production_by_id(&r, "P3").remaining_quantity, 8.0);
        assert_eq!(r.report.last().unwrap().fulfillment_quantity, 2.0);
    }

    #[test]
    fn shortfall_leaves_demand_unmet_and_production_empty() {
        let r = match_production_to_demand(
            &[dem("D1", 20.0, date(2026, 3, 1))],
            &[prod("P1", 7.0, date(2026, 2, 1))],
        )
        .unwrap();

        let d = demand_by_id(&r, "D1");
        assert_eq!(d.unmet_quantity, 13.0);
        assert!(!d.fully_matched);
        assert_eq!(r.report[0].fulfillment_quantity, 7.0);
        assert_eq!(production_by_id(&r, "P1").remaining_quantity, 0.0);
    }

    #[test]
    fn equal_due_dates_keep_input_order() {
        let same = date(2026, 5, 1);
        let r = match_production_to_demand(
            &[dem("A", 3.0, same), dem("B", 3.0, same)],
            &[prod("P1", 3.0, date(2026, 1, 1))],
        )
        .unwrap();

        assert_eq!(r.report.len(), 1);
        assert_eq!(r.report[0].demand_id, "A");
    }

    #[test]
    fn output_rows_are_in_fifo_order() {
        let r = match_production_to_demand(
            &[
                dem("D-late", 1.0, date(2026, 9, 1)),
                dem("D-early", 1.0, date(2026, 1, 1)),
            ],
            &[
                prod("P-late", 1.0, date(2026, 8, 1)),
                prod("P-early", 1.0, date(2026, 1, 1)),
            ],
        )
        .unwrap();

        let demand_ids: Vec<_> = r.demand.iter().map(|d| d.id.as_str()).collect();
        assert_eq!(demand_ids, vec!["D-early", "D-late"]);
        let prod_ids: Vec<_> = r.production.iter().map(|p| p.id.as_str()).collect();
        assert_eq!(prod_ids, vec!["P-early", "P-late"]);
    }
}
