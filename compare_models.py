import pandas as pd
import sys

print("=" * 80)
print("HEALTHCARE SIMULATION: FEE-FOR-SERVICE vs CAPITATION COMPARISON")
print("=" * 80)

try:
    # Read capitation model
    df_cap = pd.read_excel('test_results/IncomeStatement_Capitation_101.xlsx', 
                          sheet_name='Statement')
    
    print("\n📊 CAPITATION MODEL - Student 101")
    print("-" * 80)
    
    # Get period 1 data (column index 2, since 0=Item, 1=Period0, 2=Period1)
    cap_data = df_cap.set_index('Item')[1]
    
    print(f"  Capitation Revenue:       ${cap_data['Capitation Revenue']:>12,.0f}")
    print(f"  Other Billings:           ${cap_data['Other Billings']:>12,.0f}")
    print(f"  Total Billings:           ${cap_data['Total Billings']:>12,.0f}")
    print(f"  Total Collections:        ${cap_data['Total Collections']:>12,.0f}")
    print(f"  Billing Costs:            ${cap_data['Billing cost']:>12,.0f}")
    print(f"  Gross Revenue:            ${cap_data['Gross Revenue']:>12,.0f}")
    print()
    print(f"  Provider Salaries:        ${cap_data['Provider salaries']:>12,.0f}")
    print(f"  Employee Salaries:        ${cap_data['Employee salaries']:>12,.0f}")
    print(f"  Malpractice Insurance:    ${cap_data['Malpractice insurance']:>12,.0f}")
    print(f"  Other Costs:              ${cap_data['Other costs: rent, telephone and internet, EMR, office supplies, liability insurance']:>12,.0f}")
    print(f"  Addon Expenses:           ${cap_data['Addon Expenses']:>12,.0f}")
    print(f"  Added Space:              ${cap_data['Added Space']:>12,.0f}")
    print(f"  Total Expenses:           ${cap_data['Total Expenses']:>12,.0f}")
    print()
    print(f"  NET REVENUE:              ${cap_data['Net Revenue']:>12,.0f}")
    
    print("\n" + "=" * 80)
    print("💡 KEY OBSERVATIONS")
    print("=" * 80)
    
    print("\nCAPITATION MODEL CHARACTERISTICS:")
    print(f"  • Primary care revenue is FLAT: $2,025,000 for 3 months")
    print(f"  • Revenue = {15} providers × 2,500 patients × $18.67 avg PMPM × 3 months")
    print(f"  • Revenue is PREDICTABLE regardless of visit volume")
    print(f"  • Practice incentivized to keep patients healthy (fewer visits = higher profit)")
    
    cap_revenue = cap_data['Capitation Revenue']
    other_billings = cap_data['Other Billings']
    total_revenue = cap_data['Gross Revenue']
    total_expenses = cap_data['Total Expenses']
    net_revenue = cap_data['Net Revenue']
    
    print(f"\nFINANCIAL METRICS:")
    print(f"  • Operating Margin: {(net_revenue / total_revenue * 100):.1f}%")
    print(f"  • Revenue per Provider: ${cap_revenue / 15:,.0f}")
    print(f"  • Cost per Provider: ${total_expenses / 15:,.0f}")
    
    if net_revenue < 0:
        print(f"\n⚠️  WARNING: Practice is LOSING ${abs(net_revenue):,.0f} under this scenario")
        print(f"  • This is due to high staffing costs relative to capitation rates")
        print(f"  • Practice needs to optimize staff-to-provider ratio")
    
    print("\n" + "=" * 80)
    print("📈 REVENUE MODEL COMPARISON")
    print("=" * 80)
    
    # Estimated FFS revenue (based on typical visit patterns)
    estimated_ffs = 1_597_860  # From earlier calculation
    
    print(f"\n  Capitation Revenue:      ${cap_revenue:>12,.0f}")
    print(f"  Est. FFS Revenue:        ${estimated_ffs:>12,.0f}")
    print(f"  Difference:              ${cap_revenue - estimated_ffs:>12,.0f}")
    print(f"  Percent Change:          {((cap_revenue - estimated_ffs) / estimated_ffs * 100):>11.1f}%")
    
    print("\n" + "=" * 80)
    print("🎓 EDUCATIONAL INSIGHTS FOR STUDENTS")
    print("=" * 80)
    
    print("""
1. CAPITATION ADVANTAGES:
   • Predictable monthly revenue stream
   • Incentive for preventive care and population health
   • Less administrative burden (no per-visit billing)
   • Rewards efficiency - fewer unnecessary visits

2. CAPITATION RISKS:
   • Revenue doesn't increase with patient acuity
   • Must carefully manage patient panel size
   • High-cost patients can erode margins
   • Need strong cost controls

3. BUSINESS IMPLICATIONS:
   • Optimal staff-to-provider ratio becomes critical
   • Patient selection and risk adjustment matter
   • Prevention programs become profit centers
   • Technology/efficiency investments pay off faster
    """)
    
except Exception as e:
    print(f"\n❌ Error: {e}")
    print("\nMake sure you've run Simulation_Capitation_Test.py first!")
    sys.exit(1)

print("=" * 80)

