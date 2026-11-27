# Real Estate Joint Venture and Distribution Waterfall

## Step 3: Fixed JV structure

### Purpose

The model will allocate dated equity cash flows between a capital partner (LP) and an operating partner (GP). It will demonstrate return of capital, an accrued preferred return, a GP catch-up and performance-based promote tiers.

The JV waterfall will sit downstream of the property and debt calculations. It will not change property NOI, debt service, exit value or the total cash available to equity.

### Source transaction

| Item | Fixed specification |
|---|---|
| Source model | Commercial Real Estate Acquisition Model |
| Source cash flow | `Returns` worksheet, net levered equity cash flow |
| Acquisition date | 1 January 2027 |
| Planned sale date | 31 December 2031 |
| Distribution frequency | Monthly |
| Currency | GBP |
| Reporting units | GBP thousands |
| Tax basis | Pre-tax |

The delivered acquisition case will remain available as the original underwriting case. Because its returns are below the preferred-return hurdle, the completed model will also include a clearly labelled illustrative performance case to demonstrate the catch-up and promote calculations. The illustrative case will change only the cash available to the JV, not the waterfall terms.

### Partners and equity funding

| Item | LP | GP |
|---|---:|---:|
| Equity contribution share | 90.0% | 10.0% |
| Initial ownership share | 90.0% | 10.0% |
| Additional capital-call share | 90.0% | 10.0% |
| Initial contribution on £27.405m equity requirement | £24.6645m | £2.7405m |

Contributions will be tracked by partner and by date. A negative JV cash flow will be treated as a capital call and funded according to the contribution shares above.

### Waterfall method

| Item | Fixed specification |
|---|---|
| Waterfall type | Whole-deal / European |
| Calculation basis | Dated partner cash flows |
| Preferred-return beneficiary | LP only |
| Preferred-return rate | 8.0% per annum |
| Preferred-return convention | Compounded monthly using the effective monthly equivalent of 8.0% annually |
| Preference accrual basis | Opening unrecovered LP capital plus opening unpaid LP preference |
| Unpaid preference | Accrues and compounds until paid |
| Capital priority | Return of contributed capital pro rata first, then LP preferred return |
| Catch-up | 100% to GP until the GP has received 20.0% of cumulative profit distributions after the LP preference |
| Final residual split | 70.0% LP / 30.0% GP above the second hurdle |
| Clawback test | Applied at final liquidation |

### Distribution tiers

Cash available for distribution will be applied sequentially.

#### Tier 1: Return of capital

Return contributed capital to the LP and GP in proportion to their unreturned capital balances. No partner may receive more capital than it has contributed.

#### Tier 2: LP preferred return

After capital has been returned, distribute 100% to the LP until all accrued and unpaid LP preferred return has been paid.

#### Tier 3: GP catch-up

After partner capital and the LP preference have been paid, distribute 100% to the GP until the GP has received 20.0% of cumulative profit distributions, excluding returned capital.

#### Tier 4: First promote band

After the catch-up, distribute incremental profit 80.0% to the LP and 20.0% to the GP until the LP achieves a 12.0% XIRR.

#### Tier 5: Second promote band

Distribute incremental profit 70.0% to the LP and 30.0% to the GP after the LP achieves a 12.0% XIRR.

### Hurdle convention

The 8.0% preferred return is an accrued balance calculated monthly. The 12.0% hurdle is measured using the LP's dated cash flows and `XIRR`.

Where a distribution crosses the 12.0% hurdle, the model will calculate the exact cash required to reach the hurdle before applying the 70.0% / 30.0% residual split. It will not allocate the entire distribution using the post-hurdle split.

### Interim distributions

Interim operating distributions will pass through the same sequential waterfall as sale proceeds. The model will track after every distribution date:

- Unreturned LP and GP capital.
- Accrued and unpaid LP preference.
- Cumulative LP and GP profit distributions.
- GP catch-up still required.
- The active promote tier.

### Capital calls

Negative JV cash flows after acquisition will be funded 90.0% by the LP and 10.0% by the GP. Each contribution will increase the applicable unreturned-capital balance. LP contributions will begin earning the preferred return from their contribution date.

### Clawback

At final liquidation, the model will compare actual cumulative GP profit distributions with the amount permitted by the final whole-deal economics. Any excess will be shown as a GP clawback payable to the LP, subject to total promote distributions previously received by the GP.

### Required outputs

The completed model will calculate:

- Total LP and GP contributions.
- Return of capital by partner.
- LP preferred return paid and unpaid.
- GP catch-up distributions.
- Promote distributions by tier.
- GP clawback, if any.
- LP and GP net cash flows by date.
- LP and GP XIRR and equity multiple.
- Total JV XIRR and equity multiple before the waterfall.
- GP promote value and effective share of total JV profit.

### Boundary tests

The waterfall must work when:

- Total proceeds are below contributed capital.
- Capital is returned but the LP preference is only partly paid.
- The LP preference is fully paid but the GP catch-up is only partly paid.
- A distribution lands exactly on the 12.0% hurdle.
- A distribution crosses the 12.0% hurdle.
- Additional capital is called during ownership.
- Interim distributions are followed by a weaker-than-expected exit.
- Final liquidation creates a GP clawback.

### Scope exclusions

The initial version will not model:

- Multiple LPs or multiple GP entities.
- Partner defaults or dilution remedies.
- Management, acquisition or disposition fees paid outside the waterfall.
- Tax distributions or partner-specific tax attributes.
- Preferred equity senior to the LP and GP common equity.
- Transfer restrictions or changes in ownership percentages.

### Completion criterion for Step 3

Step 3 is complete when the workbook uses these terms as its only authoritative waterfall assumptions and every tier, partner return and check traces back to them.
