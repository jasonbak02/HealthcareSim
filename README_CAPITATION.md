# Healthcare Simulation - Capitation Model

## Overview
This capitation feature adds a hybrid payment model to the existing healthcare simulation, allowing students to compare **Fee-for-Service** (FFS) vs **Capitation** payment models.

## Files Created

### Production Files (use with actual database)
- **`Simulation_Capitation.py`** - Production version that connects to MySQL database
  - Reads from `minorsimv3` database
  - Outputs to `/home/simadm1/MinorSim/healthcare/results/`
  - Generates files named: `IncomeStatement_Capitation_[student_id].xlsx`

### Test Files (for local testing)
- **`Simulation_Capitation_Test.py`** - Test version using local CSV files
  - Reads from `test_data/` directory
  - Outputs to `test_results/` directory
  - No database connection required

- **`compare_models.py`** - Comparison analysis script
  - Analyzes capitation vs fee-for-service
  - Generates educational insights
  - Run with: `python3 compare_models.py`

### Test Data (in `test_data/`)
- `period.csv` - Game period configuration
- `provider.csv` - Provider data (doctors, NPs, PAs, etc.)
- `employee.csv` - Staff data
- `visits.csv` - Visit patterns by provider type
- `payerMix.csv` - Insurance payer distribution
- `otherRevenue.csv` - Ancillary services revenue
- `addon.csv` - Addon service selections
- `staff_parm.csv` - Staff adjustment parameters
- `addon_parm.csv` - Addon service cost/revenue parameters

### Output Files (in `test_results/`)
- `IncomeStatement_Capitation_101.xlsx` - Student 101's income statement
- `IncomeStatement_Capitation_period0.xlsx` - Baseline period
- `Details_Capitation.xlsx` - Detailed calculation workbook

## Capitation Model Specifications

### Capitated Providers (Primary Care)
These providers receive **fixed per-member-per-month (PMPM)** payments:

| Provider Type | Panel Size | PMPM Rate | Revenue per Provider (3 months) |
|--------------|------------|-----------|--------------------------------|
| **Family Practice** | 2,500 patients | $20/month | $150,000 |
| **Internal Medicine** | 2,500 patients | $20/month | $150,000 |
| **Pediatrics** | 2,500 patients | $15/month | $112,500 |
| **Nurse Practitioner** | 2,500 patients | $20/month | $150,000 |
| **Physician Assistant** | 2,500 patients | $20/month | $150,000 |

### Fee-for-Service Providers (Specialists & Ancillary)
These continue to bill per service:
- Cardiologists
- Physical Therapists
- Dieticians
- Counselors
- All addon services (MRI, X-ray, EKG, lab tests, etc.)

## Revenue Calculation Example

**Student 101, Period 1:**
- 4 Family Practice providers → 4 × $150,000 = $600,000
- 3 Internal Medicine providers → 3 × $150,000 = $450,000
- 2 Pediatrics providers → 2 × $112,500 = $225,000
- 4 Nurse Practitioners → 4 × $150,000 = $600,000
- 2 Physician Assistants → 2 × $150,000 = $300,000
- **Total Capitation Revenue: $2,175,000** (for 3 months)
- Other Billings (specialists/addons): $445,500
- **Total Revenue: $2,620,500**

## Key Comparison: FFS vs Capitation

| Metric | Fee-for-Service | Capitation | Difference |
|--------|----------------|------------|------------|
| Primary Care Revenue | ~$1,597,860 | $2,025,000 | +$427,140 (+26.7%) |
| Revenue Predictability | Variable | Fixed | More stable |
| Billing Complexity | High | Low | Simpler |
| Volume Incentive | Increase visits | Decrease visits | Reversed |
| Risk | Provider bears low risk | Provider bears high risk | Higher risk |

## Educational Value

Students learn:

### 1. Payment Model Trade-offs
- **Capitation**: Predictable revenue but fixed regardless of patient complexity
- **FFS**: Revenue scales with volume but requires more visits to maintain income

### 2. Operational Implications
- **Staff-to-Provider Ratio**: Critical under capitation (affects margin)
- **Prevention Programs**: Become profit centers under capitation
- **Patient Panel Size**: Key driver of revenue under capitation
- **Cost Management**: More important under capitation

### 3. Strategic Considerations
- Panel composition (healthy vs. sick patients)
- Efficiency improvements yield direct profit
- Technology ROI changes under different models
- Risk adjustment and patient selection

## Running the Simulations

### For Production (with database):
```bash
python3 Simulation.py              # Original FFS model
python3 Simulation_Capitation.py   # Capitation model
```

### For Testing (local files):
```bash
python3 Simulation_Capitation_Test.py   # Generate capitation results
python3 compare_models.py                # View comparison
```

## Output File Structure

Each Excel file contains multiple sheets:

### Main Income Statement Sheet
| Item | Period 0 | Period 1 |
|------|----------|----------|
| Capitation Revenue | $1,725,000 | $2,025,000 |
| Other Billings | $363,000 | $445,500 |
| Total Collections | $1,670,400 | $1,976,400 |
| Gross Revenue | $1,524,240 | $1,803,465 |
| Total Expenses | $1,076,070 | $3,227,731 |
| **Net Revenue** | **$448,170** | **-$1,424,266** |

### Supporting Sheets
- **Provider** - Provider details by month
- **Employee** - Staff details by month
- **Visits** - Visit patterns and hours
- **Capitation_Revenue** - Breakdown of capitation calculations
- **Addon** - Ancillary service revenue/costs
- **PayerMix** - Insurance distribution (not used for capitated revenue)

## Key Differences from Original Simulation

### 1. Revenue Calculation
- **Original**: `Revenue = Visits × Payer_Rate × Collection_Rate`
- **Capitation**: `Revenue = Providers × Panel_Size × PMPM × Months`

### 2. File Naming
- **Original**: `IncomeStatement_[ID].xlsx`
- **Capitation**: `IncomeStatement_Capitation_[ID].xlsx`

### 3. Sheet Names
- **Original**: "Visit_pay" sheet
- **Capitation**: "Capitation_Revenue" sheet

### 4. Revenue Line Item
- **Original**: "Provider Billings"
- **Capitation**: "Capitation Revenue"

## Implementation Notes

### Database Schema (for production)
No changes required to database schema. The capitation calculation uses existing data:
- Reads `service_prod_num_mo` to count active providers
- Identifies provider types from `Provider` field
- Applies PMPM rates based on provider type

### Constants (in code)
```python
panel_size = 2500           # Patients per provider
pmpm_adult = 20            # Per member per month (adult providers)
pmpm_pediatric = 15        # Per member per month (pediatrics)
num_months = 3             # Months in period
```

These can be adjusted to model different capitation scenarios.

## Testing Recommendations

1. **Compare Period 0**: Both models should show similar revenue (baseline)
2. **Vary Provider Mix**: Test with different combinations of provider types
3. **Test Edge Cases**:
   - Zero providers of a type
   - Very high provider counts (>30)
   - Mixed hiring/firing scenarios

## Future Enhancements

Potential additions:
1. **Risk Adjustment**: Adjust PMPM rates based on patient acuity
2. **Quality Bonuses**: Add performance-based payments
3. **Shared Savings**: Hybrid model combining FFS and capitation
4. **Stop-Loss Protection**: Cap losses for high-cost patients
5. **Variable Panel Sizes**: Allow different panel sizes per provider

## Questions or Issues?

Contact: Robert R. Karpman, M.D., M.B.A
Email: RK395@Cornell.edu
Dyson School of Applied Management
Cornell S.C. Johnson College of Business
