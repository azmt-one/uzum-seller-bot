# R101 scope guard

R101 changes only historical loss reconciliation hooks and admin loss diagnostics.

- FBS/DBS order lists are not queried by loss-history Seller or manager routes.
- Known FBS/DBS finance rows are excluded from the loss ledger.
- Incomplete historical reconciliation cannot certify an empty loss registry.
- Shared Uzum clients, FBS/DBS order watchers, sales notifications, reviews, slots and subscriptions are unchanged.
