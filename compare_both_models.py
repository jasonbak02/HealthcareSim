import pandas as pd
import sys

print("=" * 100)
print(" " * 20 + "HEALTHCARE SIMULATION: PAYMENT MODEL COMPARISON")
print("=" * 100)

try:
    # Read FEE-FOR-SERVICE model
    df_ffs = pd.read_excel('test_results_ffs/IncomeStatement_101.xlsx', sheet_name='Statement')

    # Read CAPITATION model
    df_cap = pd.read_excel('test_results/IncomeStatement_Capitation_101.xlsx', sheet_name='Statement')

    # Get period 1 data (column index 2: 0=Item, 1=Period0, 2=Period1)
    ffs_data = df_ffs.set_index('Item')[1]
    cap_data = df_cap.set_index('Item')[1]

    print("\n" + "=" * 100)
    print(" " * 35 + "STUDENT 101 - PERIOD 1")
    print("=" * 100)

    print(f"\n{'METRIC':<60} {'FEE-FOR-SERVICE':>18} {'CAPITATION':>18}")
    print("-" * 100)

    # Revenue Section
    print("\nREVENUE:")
    ffs_provider = ffs_data['Provider Billings']
    cap_provider = cap_data['Capitation Revenue']
    diff_provider = cap_provider - ffs_provider
    pct_provider = (diff_provider / ffs_provider * 100) if ffs_provider != 0 else 0

    print(f"  Primary Care Revenue                                     ${ffs_provider:>16,.0f}  ${cap_provider:>16,.0f}  (+${diff_provider:>11,.0f}, +{pct_provider:>5.1f}%)")

    other_ffs = ffs_data['Other Billings']
    other_cap = cap_data['Other Billings']
    print(f"  Other Billings (Specialists/Addons)                     ${other_ffs:>16,.0f}  ${other_cap:>16,.0f}")

    total_bill_ffs = ffs_data['Total Billings']
    total_bill_cap = cap_data['Total Billings']
    print(f"  Total Billings                                           ${total_bill_ffs:>16,.0f}  ${total_bill_cap:>16,.0f}")

    total_coll_ffs = ffs_data['Total Collections']
    total_coll_cap = cap_data['Total Collections']
    print(f"  Total Collections (after collection rate)               ${total_coll_ffs:>16,.0f}  ${total_coll_cap:>16,.0f}")

    bill_cost_ffs = ffs_data['Billing cost']
    bill_cost_cap = cap_data['Billing cost']
    print(f"  Billing Costs (7% of billings)                          ${bill_cost_ffs:>16,.0f}  ${bill_cost_cap:>16,.0f}")

    gross_ffs = ffs_data['Gross Revenue']
    gross_cap = cap_data['Gross Revenue']
    diff_gross = gross_cap - gross_ffs
    pct_gross = (diff_gross / gross_ffs * 100) if gross_ffs != 0 else 0
    print(f"  Gross Revenue                                            ${gross_ffs:>16,.0f}  ${gross_cap:>16,.0f}  (+${diff_gross:>11,.0f}, +{pct_gross:>5.1f}%)")

    # Expenses Section
    print("\nEXPENSES:")
    prov_sal_ffs = ffs_data['Provider salaries']
    prov_sal_cap = cap_data['Provider salaries']
    print(f"  Provider Salaries                                        ${prov_sal_ffs:>16,.0f}  ${prov_sal_cap:>16,.0f}")

    emp_sal_ffs = ffs_data['Employee salaries']
    emp_sal_cap = cap_data['Employee salaries']
    print(f"  Employee Salaries                                        ${emp_sal_ffs:>16,.0f}  ${emp_sal_cap:>16,.0f}")

    malp_ffs = ffs_data['Malpractice insurance']
    malp_cap = cap_data['Malpractice insurance']
    print(f"  Malpractice Insurance                                    ${malp_ffs:>16,.0f}  ${malp_cap:>16,.0f}")

    other_costs_ffs = ffs_data['Other costs: rent, telephone and internet, EMR, office supplies, liability insurance']
    other_costs_cap = cap_data['Other costs: rent, telephone and internet, EMR, office supplies, liability insurance']
    print(f"  Other Costs (rent, utilities, EMR, etc.)                 ${other_costs_ffs:>16,.0f}  ${other_costs_cap:>16,.0f}")

    addon_ffs = ffs_data['Addon Expenses']
    addon_cap = cap_data['Addon Expenses']
    print(f"  Addon Expenses                                           ${addon_ffs:>16,.0f}  ${addon_cap:>16,.0f}")

    space_ffs = ffs_data['Added Space']
    space_cap = cap_data['Added Space']
    print(f"  Added Space                                              ${space_ffs:>16,.0f}  ${space_cap:>16,.0f}")

    total_exp_ffs = ffs_data['Total Expenses']
    total_exp_cap = cap_data['Total Expenses']
    print(f"  Total Expenses                                           ${total_exp_ffs:>16,.0f}  ${total_exp_cap:>16,.0f}")

    # Net Revenue
    print("\nBOTTOM LINE:")
    net_ffs = ffs_data['Net Revenue']
    net_cap = cap_data['Net Revenue']
    diff_net = net_cap - net_ffs

    print(f"  NET REVENUE (Profit/Loss)                                ${net_ffs:>16,.0f}  ${net_cap:>16,.0f}  (+${diff_net:>11,.0f})")

    # Key Metrics
    print("\n" + "=" * 100)
    print(" " * 38 + "KEY PERFORMANCE METRICS")
    print("=" * 100)

    print(f"\n{'METRIC':<60} {'FEE-FOR-SERVICE':>18} {'CAPITATION':>18}")
    print("-" * 100)

    # Operating Margin
    op_margin_ffs = (net_ffs / gross_ffs * 100) if gross_ffs != 0 else 0
    op_margin_cap = (net_cap / gross_cap * 100) if gross_cap != 0 else 0
    print(f"  Operating Margin (Net/Gross)                             {op_margin_ffs:>17.1f}%  {op_margin_cap:>17.1f}%")

    # Revenue per Provider (15 providers)
    num_providers = 15
    rev_per_prov_ffs = ffs_provider / num_providers
    rev_per_prov_cap = cap_provider / num_providers
    print(f"  Revenue per Provider ({num_providers} providers)                        ${rev_per_prov_ffs:>16,.0f}  ${rev_per_prov_cap:>16,.0f}")

    # Cost per Provider
    cost_per_prov_ffs = total_exp_ffs / num_providers
    cost_per_prov_cap = total_exp_cap / num_providers
    print(f"  Cost per Provider                                        ${cost_per_prov_ffs:>16,.0f}  ${cost_per_prov_cap:>16,.0f}")

    # Profit per Provider
    profit_per_prov_ffs = net_ffs / num_providers
    profit_per_prov_cap = net_cap / num_providers
    print(f"  Profit/(Loss) per Provider                               ${profit_per_prov_ffs:>16,.0f}  ${profit_per_prov_cap:>16,.0f}")

    # Break-even analysis
    print(f"\n  Break-even Revenue Needed:                               ${total_exp_ffs:>16,.0f}  ${total_exp_cap:>16,.0f}")
    shortfall_ffs = total_exp_ffs - gross_ffs
    shortfall_cap = total_exp_cap - gross_cap
    print(f"  Revenue Shortfall:                                       ${shortfall_ffs:>16,.0f}  ${shortfall_cap:>16,.0f}")

    # Summary
    print("\n" + "=" * 100)
    print(" " * 42 + "COMPARISON SUMMARY")
    print("=" * 100)

    print(f"\n✓ Capitation provides ${diff_provider:,.0f} MORE primary care revenue than FFS (+{pct_provider:.1f}%)")
    print(f"✓ Capitation gross revenue is ${diff_gross:,.0f} higher than FFS (+{pct_gross:.1f}%)")
    print(f"✓ Capitation improves net income by ${diff_net:,.0f}")

    if net_ffs < 0 and net_cap < 0:
        print(f"\n⚠️  BOTH models show LOSSES for this scenario:")
        print(f"   - FEE-FOR-SERVICE LOSS: ${abs(net_ffs):,.0f}")
        print(f"   - CAPITATION LOSS: ${abs(net_cap):,.0f}")
        print(f"   - Capitation reduces the loss by ${abs(diff_net):,.0f}")
        print(f"\n   ROOT CAUSE: Employee costs (${emp_sal_cap:,.0f}) are extremely high")
        print(f"               This indicates poor staff-to-provider ratio")
    elif net_cap > 0 and net_ffs < 0:
        print(f"\n✓ Capitation makes this practice PROFITABLE")
        print(f"  FFS would LOSE ${abs(net_ffs):,.0f}")
        print(f"  Capitation EARNS ${net_cap:,.0f}")

    # Educational Insights
    print("\n" + "=" * 100)
    print(" " * 37 + "EDUCATIONAL INSIGHTS")
    print("=" * 100)

    print("""
1. REVENUE PREDICTABILITY:
   • FFS: Revenue varies with visit volume - unpredictable monthly cash flow
   • Capitation: Fixed revenue per provider - predictable and stable
   • Advantage: CAPITATION for financial planning

2. VOLUME INCENTIVES:
   • FFS: More visits = More revenue → Incentive to INCREASE visits
   • Capitation: Fixed revenue → Incentive to DECREASE unnecessary visits
   • Advantage: CAPITATION for preventive care and efficiency

3. FINANCIAL RISK:
   • FFS: Provider bears low risk - gets paid per service
   • Capitation: Provider bears HIGH risk - must manage costs within fixed revenue
   • Trade-off: Stability vs. flexibility

4. OPERATIONAL EFFICIENCY:
   • FFS: Can afford more staff per visit (billing offsets cost)
   • Capitation: Must optimize staff-to-provider ratio
   • Critical metric: Employee costs as % of revenue

5. PATIENT PANEL MANAGEMENT:
   • FFS: Panel size less critical
   • Capitation: Panel size DIRECTLY determines revenue
   • Key: Maintaining full panels of 2,500 patients per provider

6. BILLING COMPLEXITY:
   • FFS: High administrative burden - must bill each visit
   • Capitation: Low administrative burden - monthly flat payment
   • Cost savings: 7% billing cost difference

7. STRATEGIC IMPLICATIONS FOR STUDENTS:
   """)

    if abs(net_cap) < abs(net_ffs):
        print("   ✓ Capitation REDUCES LOSSES - better financial outcome")

    print(f"""   • Under FFS, practice needs ${ffs_provider:,.0f} in billings but only gets ${total_coll_ffs:,.0f} after collections
   • Under Capitation, practice gets guaranteed ${cap_provider:,.0f} regardless of visit volume
   • The ${diff_provider:,.0f} revenue difference could cover {diff_provider/50000:.1f} additional mid-level staff
   • Both models struggle with high employee costs - optimization needed
    """)

    print("=" * 100)

except FileNotFoundError as e:
    print(f"\n❌ Error: Could not find one of the Excel files")
    print(f"   {e}")
    print("\nMake sure you've run both:")
    print("  1. python3 Simulation_FFS_Test.py")
    print("  2. python3 Simulation_Capitation_Test.py")
    sys.exit(1)
except Exception as e:
    print(f"\n❌ Error: {e}")
    import traceback
    traceback.print_exc()
    sys.exit(1)
