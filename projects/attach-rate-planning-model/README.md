# Attach-Rate Supply-Demand Planning Model

![Revenue at risk by month, split into the key-component cap and the network adapter shortage](../../img/attach-rate-model.png)

An Excel planning model built around one question: when customers order core systems, what else has to ship with them, and will it be there in time?

It turns demand for two core platforms (an 8-GPU server and a rack-scale system) into demand for the parts sold with them: network adapters, switches, optics and cables. It then checks that demand against supply, sets a build plan capped by key-component supply, allocates complete systems to customers, and puts a dollar value and a cause on every gap.

**[Download the workbook](./attach-rate-planning-model.xlsx)** · 7 tabs · about 1,200 live formulas · synthetic data

## How it works

Inputs → Build Plan → Attach View → Allocation → Revenue Gap → Summary

1. **Configuration mix sets the attach rate.** Parts per system depend on the network fabric the customer picks, so they are a weighted mix of the two configurations (configure-to-order).
2. **Every cycle is compared with the last.** Changes in part demand are split into a volume effect (more or fewer systems) and a mix effect (a different configuration).
3. **Each part gets an early-warning flag by month.** On-hand plus supply minus demand gives a projected position, flagged as SHORT, WATCH, EXCESS or OK.
4. **The build plan is realistic.** Required build = request + inventory target − on-hand, capped by what key-component supply can build.
5. **Only complete systems count.** A system ships only when every part it needs is covered, so the scarcest part sets the pace.
6. **Allocation trade-offs are visible.** A priority waterfall and a fair-share split sit side by side, with each customer's fill rate.
7. **Every gap has a dollar value and a cause.** Revenue at risk is split between the key-component cap and the part shortage.

## What the sample run shows

Customers moved toward the second network fabric while supplier commitments still followed the old mix. System demand alone looks fine (up $325M from the prior cycle), but the part view shows the problem underneath.

| Finding | Size |
|---|---|
| Mix shift moves adapter demand from Fabric 1 to Fabric 2 | 12,540 adapters over six months |
| Fabric 2 adapters run short from March | Peak shortfall 2,848 units; plan coverage falls to 93% |
| Fabric 1 adapters build excess from April | Projected stock above 30% of next month's demand |
| Rack-scale system capped by key-component supply from March | 71 racks unmet |
| Optics tight against the full request but cover the plan | Watch flag from April |
| Revenue at risk over six months | $369M of $8.42B (4.4%): $272M key-component cap, $97M one part |
| Allocation choice when racks are short | Lowest-priority customer at 58% fill under priority vs. about 94% for everyone under fair share |

## Try it

- Start on **Summary** for the headline numbers, exceptions and recommended actions.
- On **Inputs**, change a yellow cell (for example the Fabric 1 mix for SYS-B) and every tab updates.
- On **Allocation**, switch the platform in cell C4.

## Checking the numbers

`verify_model.py` rebuilds the whole model in plain Python and compares every key output with the workbook (build plan, part demand, positions, flags, coverage, complete sets, revenue). It reports 0 mismatches.

```
pip install openpyxl
python verify_model.py
```

## Tools

Excel (SUMIF, INDEX/MATCH, conditional formatting, data validation, charts), Python (openpyxl) for building and validating the workbook. I used AI-assisted tools (Claude) to speed up the build and checked the outputs against the independent Python model.

## Note

All data is synthetic. SYS-A, SYS-B, NIC-F1 and the other names are generic placeholders, not any company's products, prices or plans.
