# Changelog

All notable changes to this project are listed here.

## [Unreleased]

- Cancellations are now netted against the same customer's earlier orders of the
  same item (most recent first) instead of only being dropped, so revenue and
  order days are net. The cleaning counts split them into
  `cancellation_matched`, `cancellation_unmatched` and `cancelled_in_full`.
  On the full data, customer 12346 (one order of 74,215 units cancelled 16
  minutes later) is no longer on the call list.
- The Call List and Account Lookup show a synthetic account owner, one of five
  made-up names chosen by a hash of the customer ID, under the header
  "Owner (synthetic, not in the source data)". An owner filter cell on the Call
  List shows one owner's overdue count and revenue at risk.

