"""Page-based pricing check: old file metering vs monthly page allowances.

Synthetic account archetypes only. No user data, no demand claim: this
checks who each meter stops, and the worst case each meter allows, at
the $9 Pro price. AI page cost uses the roughly $0.01 per page figure
stated in the README cost note, so treat the margin line as a planning
estimate, not a measured bill.

Run: python3 benchmarks/pricing_pages.py
"""
from __future__ import annotations

PRO_PRICE_USD = 9.0
AI_COST_PER_PAGE_USD = 0.01
AI_INCLUDED_PAGES = 200

# Old meter: files per day times pages per file, over a 30-day month.
OLD_FREE_PAGES_MONTH = 5 * 10 * 30
OLD_PRO_PAGES_MONTH = 500 * 200 * 30
# New meter: monthly page allowances, daily file caps kept as guards.
NEW_FREE_PAGES_MONTH = 50
NEW_PRO_PAGES_MONTH = 1000

# (label, pages wanted per month, scanned pages within that)
ARCHETYPES = [
    ("occasional", 20, 0),
    ("freelancer", 300, 40),
    ("bookkeeper", 800, 150),
    ("heavy", 3000, 600),
    ("abuser", 100000, 0),
]


def main() -> None:
    print(f"{'archetype':<12} {'pages/mo':>9} {'old free':>9} "
          f"{'new free':>9} {'old pro':>9} {'new pro':>9}")
    for label, pages, _scanned in ARCHETYPES:
        row = [label, pages]
        for cap in (OLD_FREE_PAGES_MONTH, NEW_FREE_PAGES_MONTH,
                    OLD_PRO_PAGES_MONTH, NEW_PRO_PAGES_MONTH):
            row.append("fits" if pages <= cap else "capped")
        print(f"{row[0]:<12} {row[1]:>9} {row[2]:>9} {row[3]:>9} "
              f"{row[4]:>9} {row[5]:>9}")

    print()
    print(f"worst-case pages per month, old Pro meter: "
          f"{OLD_PRO_PAGES_MONTH:,}")
    print(f"worst-case pages per month, new Pro meter: "
          f"{NEW_PRO_PAGES_MONTH:,}")
    print(f"revenue per page at full new Pro allowance: "
          f"${PRO_PRICE_USD / NEW_PRO_PAGES_MONTH:.4f}")
    ai_cost = AI_INCLUDED_PAGES * AI_COST_PER_PAGE_USD
    print(f"included AI pages at full use: {AI_INCLUDED_PAGES} pages, "
          f"about ${ai_cost:.2f} of the ${PRO_PRICE_USD:.0f} price, "
          f"before hosting, payment fees, and support")

    # The point of the change, as checks rather than prose.
    assert OLD_PRO_PAGES_MONTH == 3_000_000
    assert NEW_PRO_PAGES_MONTH == 20 * NEW_FREE_PAGES_MONTH
    assert AI_INCLUDED_PAGES < NEW_PRO_PAGES_MONTH
    fits = {label: pages <= NEW_PRO_PAGES_MONTH
            for label, pages, _ in ARCHETYPES}
    assert fits == {"occasional": True, "freelancer": True,
                    "bookkeeper": True, "heavy": False, "abuser": False}
    free_fits = {label: pages <= NEW_FREE_PAGES_MONTH
                 for label, pages, _ in ARCHETYPES}
    assert free_fits["occasional"] and not free_fits["freelancer"]
    print("\npricing checks passed")


if __name__ == "__main__":
    main()
