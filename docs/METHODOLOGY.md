# Assessment Methodology

This document explains how ElectroReports turns field readings into statuses, priorities and report statements. It describes what the code does today (`v1.0-rc1`). The governing field standard is [ETPL ESHA Reporting & Field Standard v0.4 (draft)](standard/ETPL_ESHA_Reporting_Standard_v0.4_DRAFT.md). Where the two differ, the register and the code are the current implementation, and the standard will be revised to match on approval.

---

## 1. Where every limit comes from

No limit, formula or classification is hard-coded in a report. Each one is resolved from the **Standards Acceptance List, ET-D03-REG-002** ([`config/ET-D03-REG-002_Standards_Acceptance_List.json`](../config/ET-D03-REG-002_Standards_Acceptance_List.json)), loaded by [`src/acceptance.js`](../src/acceptance.js).

```mermaid
flowchart LR
    A[Project] --> B{Client profile<br/>exists?}
    B -- No --> D[ETPL-DEFAULT profile]
    B -- Yes --> C[Client profile<br/>overrides listed criteria only]
    C --> E[Resolved profile]
    D --> E
    E --> F[Assessment engine<br/>reportModel.js]
    E --> G[Basis of Assessment table<br/>printed in the report]
    F --> H[Statuses · priorities · CAP]
```

Each criterion carries a **basis**, which the report prints next to the value:

| Basis | Meaning | Printed as |
|---|---|---|
| `standard` | The value or rule is stated in the cited clause | Standard |
| `etpl_acceptance` | ETPL's adopted criterion; the standard sets no number | ETPL acceptance criterion |
| `client_spec` | Taken from the client's or utility's specification | Client specification |

Because the Basis of Assessment table and the calculations read the same resolved profile, the clause printed in the report always matches the value actually used.

### Criteria in ETPL-DEFAULT (register revision R2, draft)

| ID | Test | Parameter | Basis | Source |
|---|---|---|---|---|
| SOIL-METHOD | Soil resistivity | Wenner 4-probe, ρ = 2πaR | Standard | IS 3043:2018 Cl. 40.3, 40.4.1 |
| SOIL-CLASS | Soil resistivity | Corrosivity classification | Standard | IS 3043:2018 Cl. 13.6.1, Table 4 |
| PIT-ROD | Earth electrode | Limit, rod / pipe | Standard | IS 3043:2018 Cl. 14.2.2 |
| PIT-PLATE | Earth electrode | Limit, plate | Standard | IS 3043:2018 Cl. 14.2.1 |
| PIT-STRIP | Earth electrode | Limit, strip / conductor | Standard | IS 3043:2018 Cl. 14.2.3 |
| PIT-METHOD | Earth electrode | Fall of potential, 61.8 %; 50 / 70 % check agreement 5 % | Standard + ETPL | IS 3043:2018 Cl. 41, 41.1 |
| PIT-BAND | Earth electrode | Status bands | ETPL | ESHA Standard 2.2 |
| PIT-PRIORITY | Earth electrode | P1 / P2 / P3 | ETPL | ESHA Standard 2.2, Part 3 |
| PIT-CONN | Earth electrode | Two earth connections | Standard | IS 3043:2018 Cl. 4.2 |
| CONT-LIMIT | Earth continuity | < 1 Ω | ETPL | from IS 3043:1987 Cl. 22.2.3 (superseded) |
| LOOP-LIMIT | Loop impedance | Zs ≤ 1.8 Ω, all three phases | ETPL | IS/IEC 60364-4-41; IS 3043:2018 Cl. 42 (method) |
| PFC-RULE | Prospective fault current | Breaking capacity > max(PFC, PSC) | Standard | IS/IEC 60364-4-43 Cl. 434.5.1 |
| RISER-LIMIT | Riser integrity | Both readings ≤ 1 Ω | ETPL | IEEE 81-2012 Cl. 10 (no numeric limit) |
| GND-LIMIT | Ground resistance | Limit of the associated electrode | Standard | IS 3043:2018 Cl. 14.2 |
| ST-LIMIT | Step & touch | Tolerable voltages, If/It scaling, Cs | Standard | IS 3043:2018 Cl. 10.3; IEEE 81-2012 Cl. 9 |
| ST-METHOD | Step & touch | Injected-current method | Standard | IEEE 81-2012 Cl. 9.2, 9.3, 9.5 j |
| TOWER-ZSAT | Tower footing | Zt vs Zsat (default 10 Ω) | ETPL | Utility / client specification |
| OVERALL | All | Overall test status | ETPL | ESHA Standard 2.10 |
| RETEST | All | Re-test interval | Standard | IS 3043:2018 Cl. 38.4.1, 38.4.2 |

A `CLIENT-TEMPLATE` profile shows how to override criteria (for example a utility's loop limit or tower Zsat) without touching the defaults.

---

## 2. Status vocabulary

| Status | Meaning |
|---|---|
| **Healthy** | Within the limit |
| **Warning** | Within the limit but above 90 % of it (electrode and ground resistance) |
| **>Permissible Limit** / Above limit | Exceeds the limit |
| **Not Measurable** | Reading could not be taken (for example a buried chamber) |
| **Not Assessable** | Reading taken, but a required input is missing (for example device breaking capacity) |
| **Pending** | Not enough data yet (for example soil unit not ticked) |

Not Measurable and Not Assessable points are excluded from pass rates and counted separately. They are never counted as Healthy.

---

## 3. Test-by-test method

### 3.1 Soil resistivity — MS-01

- **Method:** Wenner four-probe, probes 10–15 cm deep, equal spacing *a* (IS 3043:2018 Cl. 40.4.1).
- **Calculation:** $\rho = 2\pi a R$ for each spacing and direction (Cl. 40.3). The app records the measured *R* beside each ρ so the calculation can be traced.
- **Reported:** ρ per spacing per direction, mean per spacing, location average, site average, a ρ-vs-spacing chart per location, weather and ground condition.
- **Classification:** corrosivity per IS 3043:2018 Table 4. There is **no pass/fail**.

| ρ (Ω·m) | Class |
|---|---|
| < 25 | Severely corrosive |
| 25 – 50 | Moderately corrosive |
| 50 – 100 | Mildly corrosive |
| > 100 | Very mildly corrosive |

- **Daily reports:** a day without its own soil readings uses the project's soil data from the same or **earlier** days only, printed as "preliminary – ρ from ‹date›". Later days are never used. With no soil data at all, electrode limits stay blank and the report says soil resistivity is required.

### 3.2 Earth electrode (pit) resistance — MS-02

The only test with P1/P2/P3 priorities.

**Standard limit by electrode type** (ρ in Ω·m; *l* and *d* entered in m and mm and converted to cm):

| Electrode | Formula | Clause |
|---|---|---|
| Rod / pipe | $R = \dfrac{100\,\rho}{2\pi l}\,\ln\!\left(\dfrac{2l}{d}\right)$ | IS 3043:2018 Cl. 14.2.2 |
| Strip / conductor | $R = \dfrac{100\,\rho}{2\pi l}\,\ln\!\left(\dfrac{4l}{d}\right)$, *d* = strip width or 2 × conductor diameter | IS 3043:2018 Cl. 14.2.3 |
| Plate | $R = \dfrac{\rho}{4}\sqrt{\dfrac{\pi}{A}}$, *A* = area of both sides (m²) | IS 3043:2018 Cl. 14.2.1 |

Note the **4l/d** for strips against **2l/d** for rods.

**Measurement:** fall of potential, potential probe at 61.8 % of the current-probe distance, with check readings at 50 % and 70 %. If either check differs from the 61.8 % reading by more than **5 %** (ETPL tolerance; Cl. 41.1.6 sets no number), the point is reported as "61.8 % value unconfirmed – re-test" and a data-gap line is added to the CAP. The test condition (isolated or grid-connected) is recorded per pit.

**Status bands:**

```mermaid
flowchart LR
    R[Measured R] --> Q1{R ≤ 0.9 × limit?}
    Q1 -- Yes --> H[Within limit]
    Q1 -- No --> Q2{R ≤ limit?}
    Q2 -- Yes --> W[Warning]
    Q2 -- No --> A[Above limit]
    N[No reading] --> NM[Not measurable]
```

**Priority:**

| Priority | Condition |
|---|---|
| **P1** | Above limit, OR not measurable, OR condition code C1, C2, C4 or C5 |
| **P2** | Warning band, OR condition code C3, C6, C7 or C8 |
| **P3** | Within limit and no condition code |

The report's status column shows the resistance result only. The priority column carries the verdict, so a corroded pit within limit reads "Within limit · P1" rather than "Healthy".

### 3.3 Earth continuity & bonding — MS-03

Measured resistance between the reference earth point and each tested point, **net of test-lead resistance**. Limit < 1 Ω (ETPL acceptance criterion, derived from the superseded IS 3043:1987 Cl. 22.2.3, and labelled as such).

### 3.4 Earth fault loop impedance — MS-04

R-E, Y-E and B-E measured per feeder, with the protective device type, rating and breaking capacity. Limit Zs ≤ 1.8 Ω by default (ETPL screening criterion; the true limit depends on the device per IS/IEC 60364-4-41, and a client profile may override it). **A panel is healthy only if all three phases pass.**

### 3.5 Prospective fault current — MS-05

- Rule: device breaking capacity (kA) **>** the higher of PFC (L-PE) and PSC (L-N).
- Breaking capacity not recorded → **Not Assessable**, plus a CAP data-gap line to obtain nameplate data.
- PSC not recorded → assessed on PFC alone, with the note "PSC not recorded; PFC (L-PE) assessed alone".

### 3.6 Riser integrity — MS-06

Two readings per riser point: towards the equipment and towards the grid, net of lead resistance. Both must be ≤ 1 Ω (ETPL acceptance criterion; IEEE 81-2012 Cl. 10 sets no numeric limit).

### 3.7 Ground (grid) resistance — MS-07

Fall-of-potential reading of the in-service grid, compared with the calculated limit of the associated electrode or a client value. The same 50 / 70 % agreement check applies.

### 3.8 Step & touch voltage — MS-08

Injected-current method (IEEE 81-2012 Cl. 9). Each measured voltage is **scaled by If/It** (fault current ÷ test current) before comparison:

$$V_{scaled} = V_{measured} \times \frac{I_f}{I_t}$$

Tolerable limits per IS 3043:2018 Cl. 10.3:

$$E_{step} = (1000 + 6\,C_s\,\rho_s)\,\frac{k}{\sqrt{t_s}} \qquad E_{touch} = (1000 + 1.5\,C_s\,\rho_s)\,\frac{k}{\sqrt{t_s}}$$

with *k* = 0.116 (50 kg) or 0.157 (70 kg), *t*ₛ = fault clearing time, and the surface-layer derating factor

$$C_s = 1 - \frac{0.09\,(1 - \rho/\rho_s)}{2h_s + 0.09}$$

Each point uses **its own surface** (gravel, concrete or bare soil). Bare soil uses the site ρ with Cs = 1. A point whose surface resistivity is missing stays Pending and names the missing input. The report lists If, If/It, *t*ₛ, ρₛ and Cs per surface, and the body weight used.

### 3.9 Tower footing — MS-09

Four feet per tower. $Z_t = \sum Z_{foot}$, compared with Zsat (default 10 Ω, from the utility specification):

| Result | Rule |
|---|---|
| Healthy | Zt ≤ Zsat |
| Marginal | Zsat < Zt ≤ 1.2 × Zsat |
| Not acceptable | Zt > 1.2 × Zsat |

A foot marked "Not given" (no earth connection) is reported as a defect and gets its own CAP line.

---

## 4. Condition codes

Ticked per point on the sheet or in the app. They feed electrode priority and the CAP.

| Code | Condition | Electrode priority | CAP clause |
|---|---|---|---|
| C1 | Electrode / strip corroded | P1 | IS 3043:2018 Cl. 38.4.3 |
| C2 | Strip or test link disconnected | P1 | IS 3043:2018 Cl. 25.6.3.4 |
| C3 | Only one earth connection (optional check) | P2 | IS 3043:2018 Cl. 4.2 |
| C4 | Buried / chamber not accessible or damaged | P1 | IS 3043:2018 Cl. 38.4.3 |
| C5 | Electrode physically damaged | P1 | IS 3043:2018 Cl. 38.4.3 |
| C6 | Loose connection / bolt | P2 | IS 3043:2018 Cl. 38.4.3 |
| C7 | Joint not cleaned, tinned or protected | P2 | IS 3043:2018 Cl. 38.4.3 |
| C8 | No tag / label | P2 | ETPL criterion |
| OTH | Other (remark required) | Reviewer assigns | — |

---

## 5. Overall status per test

```mermaid
flowchart TD
    S[All assessed points of one test] --> X[Exclude Not measurable /<br/>Not assessable — count separately]
    X --> U{Any point above limit?}
    U -- No --> H[Healthy]
    U -- Yes --> P{Pass rate ≥ 90 %?}
    P -- Yes --> M[Healthy – Minor Actions]
    P -- No --> A["&gt;Attention Required"]
```

Pass rate = points within limit ÷ assessed points. Warning-band points count as within limit (they carry P2 instead). When points were excluded, the status reads, for example, "Healthy (1 not assessed)".

---

## 6. Corrective Action Plan (CAP)

The CAP is built from the same per-point records as the summary and results tables:

- **One line per real defect:** each condition code, each point above limit, each P1/P2 electrode, each tower foot "Not given". Each line gives the observation with reading and limit as a share (for example "6.40 Ω = 94 % of the 6.83 Ω limit"), the corrective action, the priority or status, and the clause.
- **One grouped line per test for data gaps:** PSC not recorded, breaking capacity missing, unconfirmed 61.8 % readings, expired calibration. Each lists the affected points.

## 7. Consistency check

Before a final report can be rendered or approved, [`src/finalReport/data.js`](../src/finalReport/data.js) compares every count across the scope table, executive summary, results tables, priority summary and CAP. Any mismatch raises `REPORT_INCONSISTENT` and blocks release. Hand-built reports in the past contained exactly these mismatches; the check makes them impossible.

## 8. Re-testing and maintenance

Printed in every final report from the RETEST criterion: earth resistance measured annually and at least once every two years (IS 3043:2018 Cl. 38.4.2); periodic visual inspection of connections (Cl. 38.4.3); records of initial and later tests kept (Cl. 38.4.1); every CAP point re-tested after rectification, and within 30 days for P1 pits.

## 9. Role of AI

| Task | Provider | Allowed | Never |
|---|---|---|---|
| Final-report narrative (key findings, overall condition) | Claude | Wording from the computed JSON | Any figure not in the input (rejected; template text used instead) |
| Observation wording suggestions | OpenAI | Wording for flagged points, inserted only when the engineer clicks | Digits or verdict words (rejected by filter) |
| Narrative sanity check | OpenAI | Report number or verdict contradictions | Changing the report |
| Scanned-sheet transcription | Gemini | Copy what is written, with confidence | Guess, compute or fill blanks |

Every AI path has a deterministic fallback, and the report states when the narrative was not AI-written.
