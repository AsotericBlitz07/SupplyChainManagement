"""
Supply Chain Optimization - Capacitated Plant Location Model

This script optimizes manufacturing plant locations and production allocation
to minimize total costs (fixed + variable) while meeting demand constraints.

Features:
    - Multi-scenario analysis (base, fuel hike, container crisis)
    - Sensitivity analysis across a range of fuel hike percentages
    - Bar chart: shipping costs per hub
    - Heatmap: plant open/close decisions
    - Excel export of all results
    - Input validation with clear error messages
"""

import os
import pandas as pd
import matplotlib
matplotlib.use('Agg')  # Non-GUI backend — avoids Tkinter crash on Windows
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import seaborn as sns
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from pulp import (
    LpProblem,
    LpMinimize,
    LpVariable,
    lpSum,
    LpStatus,
    value,
    PULP_CBC_CMD,
)


# =============================================================================
# 1. INPUT VALIDATION
# =============================================================================

REQUIRED_FILES = {
    "data/variable_costs.xlsx": ["Variable_Cost"],
    "data/freight_costs.xlsx": None,   # matrix — checked by shape
    "data/fixed_cost.xlsx":    ["Low", "High"],
    "data/capacity.xlsx":      ["Low", "High"],
    "data/demand.xlsx":        ["Demand"],
}

LOCATIONS = ['Bhopal', 'Mumbai', 'Delhi', 'Chennai', 'Kolkata']


def validate_inputs():
    """Check all required files exist and have expected columns/indices."""
    print("Validating input files...")
    errors = []

    for filepath, expected_cols in REQUIRED_FILES.items():
        # Check file exists
        if not os.path.exists(filepath):
            errors.append(f"  ❌ Missing file: {filepath}")
            continue

        try:
            df = pd.read_excel(filepath, index_col=0)
            df.index = df.index.str.strip()

            # Check index contains expected locations
            missing_locs = [loc for loc in LOCATIONS if loc not in df.index]
            if missing_locs:
                errors.append(
                    f"  ❌ {filepath}: Missing rows for locations: {missing_locs}"
                )

            # Check expected columns exist
            if expected_cols:
                missing_cols = [c for c in expected_cols if c not in df.columns]
                if missing_cols:
                    errors.append(
                        f"  ❌ {filepath}: Missing columns: {missing_cols}"
                    )

            # For freight matrix — check it's square with right columns
            if "freight" in filepath:
                missing_cols = [loc for loc in LOCATIONS if loc not in df.columns]
                if missing_cols:
                    errors.append(
                        f"  ❌ {filepath}: Missing columns for locations: {missing_cols}"
                    )

        except Exception as e:
            errors.append(f"  ❌ Could not read {filepath}: {e}")

    if errors:
        print("\nInput validation failed with the following errors:")
        for err in errors:
            print(err)
        raise SystemExit(
            "\nPlease fix the above issues in your data files and re-run."
        )

    print("  ✅ All input files validated successfully.\n")


# =============================================================================
# 2. DATA LOADING
# =============================================================================

def load_data(freight_multiplier=1.0):
    """
    Load all input data from Excel files.

    Args:
        freight_multiplier: Scale freight costs to simulate scenarios.
                            1.0 = base case, 1.2 = 20% fuel hike, 5.0 = container crisis.
    """
    manvar_costs  = pd.read_excel("data/variable_costs.xlsx", index_col=0)
    freight_costs = pd.read_excel("data/freight_costs.xlsx",  index_col=0)
    fixed_costs   = pd.read_excel("data/fixed_cost.xlsx",     index_col=0)
    capacity      = pd.read_excel("data/capacity.xlsx",        index_col=0)
    demand        = pd.read_excel("data/demand.xlsx",          index_col=0)

    freight_costs.index = freight_costs.index.str.strip()
    manvar_costs.index  = manvar_costs.index.str.strip()

    # Apply scenario multiplier to freight costs
    freight_costs = freight_costs * freight_multiplier

    var_cost = freight_costs.add(manvar_costs['Variable_Cost'], axis=0)

    return var_cost, fixed_costs, capacity, demand


# =============================================================================
# 3. MODEL BUILDING & SOLVING
# =============================================================================

def build_model(var_cost, fixed_costs, capacity, demand):
    """Build the capacitated plant location optimization model."""
    loc  = LOCATIONS
    size = ["Low", "High"]

    model = LpProblem("Capacitated_Plant_Location_Model", LpMinimize)

    # x: units shipped from i to j
    x = LpVariable.dicts(
        "production",
        [(i, j) for i in loc for j in loc],
        lowBound=0, cat="continuous",
    )

    # y: binary — is a plant of given size open at location i?
    y = LpVariable.dicts(
        "plant",
        [(i, s) for s in size for i in loc],
        cat="Binary",
    )

    # Objective: minimise fixed + variable costs
    model += (
        lpSum([fixed_costs.loc[i, s] * y[(i, s)] for s in size for i in loc])
        + lpSum([var_cost.loc[i, j] * x[(i, j)] for i in loc for j in loc])
    )

    # Demand constraints
    for j in loc:
        model += lpSum([x[(i, j)] for i in loc]) == demand.loc[j, "Demand"]

    # Capacity constraints
    for i in loc:
        model += lpSum([x[(i, j)] for j in loc]) <= lpSum(
            [capacity.loc[i, s] * y[(i, s)] for s in size]
        )

    return model, x, y, loc, size


def solve_model(model, x, y, loc, size, var_cost, fixed_costs):
    """Solve the model and extract structured results."""
    model.solve(PULP_CBC_CMD(msg=0))

    if LpStatus[model.status] != "Optimal":
        raise RuntimeError(
            f"Solver did not find an optimal solution. Status: {LpStatus[model.status]}"
        )

    total_cost = value(model.objective)

    # ---- Fixed cost breakdown ----
    total_fixed = sum(
        fixed_costs.loc[i, s] * int(y[(i, s)].varValue)
        for s in size for i in loc
    )
    total_variable = total_cost - total_fixed

    # ---- Plant decisions ----
    plant_rows = []
    for location in loc:
        plant_rows.append({
            "Location":     location,
            "Low_Cap_Open":  int(y[(location, "Low")].varValue),
            "High_Cap_Open": int(y[(location, "High")].varValue),
        })
    df_capacity = pd.DataFrame(plant_rows).set_index("Location")

    # ---- Production allocation ----
    production_data = []
    for i in loc:
        row = {"From": i}
        for j in loc:
            qty = x[(i, j)].varValue
            row[j] = int(qty) if qty else 0
        production_data.append(row)
    df_production = pd.DataFrame(production_data).set_index("From")

    # ---- Shipping cost per hub (precise, from actual var_cost) ----
    shipping_costs = {
        i: sum(var_cost.loc[i, j] * (x[(i, j)].varValue or 0) for j in loc)
        for i in loc
    }

    return {
        "total_cost":    total_cost,
        "total_fixed":   total_fixed,
        "total_variable": total_variable,
        "df_capacity":   df_capacity,
        "df_production": df_production,
        "shipping_costs": shipping_costs,
        "status":        LpStatus[model.status],
    }


# =============================================================================
# 4. SCENARIO RUNNER
# =============================================================================

SCENARIOS = {
    "Base Case":          1.0,
    "20% Fuel Hike":      1.2,
    "Container Crisis":   5.0,
}


def run_scenario(scenario_name, freight_multiplier):
    """Run the full optimization for a given scenario and return results."""
    print(f"  Running scenario: {scenario_name} (freight ×{freight_multiplier})...")
    var_cost, fixed_costs, capacity, demand = load_data(freight_multiplier)
    model, x, y, loc, size = build_model(var_cost, fixed_costs, capacity, demand)
    results = solve_model(model, x, y, loc, size, var_cost, fixed_costs)
    results["scenario"] = scenario_name
    return results


def run_all_scenarios():
    """Run all defined scenarios and return a list of result dicts."""
    print("\n" + "=" * 60)
    print("RUNNING ALL SCENARIOS")
    print("=" * 60)
    all_results = []
    for name, multiplier in SCENARIOS.items():
        all_results.append(run_scenario(name, multiplier))
    print()
    return all_results


def print_scenario_results(results):
    """Pretty-print results for a single scenario."""
    print("\n" + "=" * 60)
    print(f"RESULTS — {results['scenario']}")
    print("=" * 60)
    print(f"  Status         : {results['status']}")
    print(f"  Total Cost     : ₹{results['total_cost']:>15,.2f}")
    print(f"  Fixed Cost     : ₹{results['total_fixed']:>15,.2f}")
    print(f"  Variable Cost  : ₹{results['total_variable']:>15,.2f}")

    print("\n  Plant Decisions:")
    for loc, row in results["df_capacity"].iterrows():
        if row["High_Cap_Open"]:
            print(f"    {loc}: HIGH capacity plant OPEN")
        elif row["Low_Cap_Open"]:
            print(f"    {loc}: LOW capacity plant OPEN")
        else:
            print(f"    {loc}: CLOSED")

    print("\n  Production Allocation (units):")
    print(results["df_production"].to_string())


# =============================================================================
# 5. SENSITIVITY ANALYSIS
# =============================================================================

def run_sensitivity_analysis(base_results):
    """
    Run sensitivity analysis across a range of fuel hike percentages.
    Uses precise fixed/variable cost split from the optimizer.
    """
    print("\n" + "!" * 60)
    print("SENSITIVITY ANALYSIS — Fuel Price Hike Impact")
    print("!" * 60)

    hike_pcts   = [0, 5, 10, 15, 20, 25, 30, 40, 50]
    total_costs = []

    for pct in hike_pcts:
        multiplier = 1 + pct / 100
        r = run_scenario(f"+{pct}% Fuel", multiplier)
        total_costs.append(r["total_cost"])

    df_sensitivity = pd.DataFrame({
        "Fuel Hike (%)": hike_pcts,
        "Total Cost (₹)": total_costs,
        "Cost Increase (₹)": [c - total_costs[0] for c in total_costs],
        "Cost Increase (%)": [
            round((c - total_costs[0]) / total_costs[0] * 100, 2) for c in total_costs
        ],
    })

    print(df_sensitivity.to_string(index=False))
    return df_sensitivity


# =============================================================================
# 6. VISUALIZATIONS
# =============================================================================

def plot_shipping_costs(all_results, output_path="charts/shipping_costs.png"):
    """Grouped bar chart of shipping costs per hub across all scenarios."""
    os.makedirs("charts", exist_ok=True)

    locations = LOCATIONS
    x_pos     = range(len(locations))
    n         = len(all_results)
    width     = 0.22
    colors    = ['steelblue', 'darkorange', 'tomato']

    fig, ax = plt.subplots(figsize=(13, 6))

    for idx, results in enumerate(all_results):
        costs  = [results["shipping_costs"][loc] for loc in locations]
        offset = (idx - n / 2 + 0.5) * width
        bars   = ax.bar(
            [p + offset for p in x_pos], costs,
            width=width, label=results["scenario"],
            color=colors[idx], edgecolor='white', linewidth=0.8,
        )
        for bar, cost in zip(bars, costs):
            if cost > 0:
                ax.text(
                    bar.get_x() + bar.get_width() / 2,
                    bar.get_height() * 1.01,
                    f'₹{cost/1e6:.1f}M',
                    ha='center', va='bottom', fontsize=7.5, fontweight='bold',
                )

    ax.set_title('Shipping Cost per Supply Hub — Scenario Comparison',
                 fontsize=14, fontweight='bold', pad=15)
    ax.set_xlabel('Manufacturing Location', fontsize=12)
    ax.set_ylabel('Shipping Cost (₹)', fontsize=12)
    ax.set_xticks(list(x_pos))
    ax.set_xticklabels(locations, fontsize=11)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(
        lambda v, _: f'₹{v/1e6:.1f}M'
    ))
    ax.legend(fontsize=10)
    ax.grid(axis='y', linestyle='--', alpha=0.5)

    plt.tight_layout()
    plt.savefig(output_path, dpi=150)
    plt.close()
    print(f"  📊 Saved: {output_path}")


def plot_plant_heatmap(all_results, output_path="charts/plant_heatmap.png"):
    """Heatmap showing which plants are open/closed per scenario."""
    os.makedirs("charts", exist_ok=True)

    rows = []
    for results in all_results:
        for loc in LOCATIONS:
            row = results["df_capacity"].loc[loc]
            if row["High_Cap_Open"]:
                label = "High Cap"
            elif row["Low_Cap_Open"]:
                label = "Low Cap"
            else:
                label = "Closed"
            rows.append({
                "Scenario": results["scenario"],
                "Location": loc,
                "Status":   label,
            })

    df_heat = pd.DataFrame(rows)
    status_map = {"Closed": 0, "Low Cap": 1, "High Cap": 2}
    df_pivot = df_heat.pivot(
        index="Scenario", columns="Location", values="Status"
    ).map(lambda s: status_map[s])

    fig, ax = plt.subplots(figsize=(9, 4))
    cmap = sns.color_palette(["#d9534f", "#f0ad4e", "#5cb85c"], as_cmap=False)

    sns.heatmap(
        df_pivot, ax=ax, annot=True, fmt='d',
        cmap=cmap, linewidths=0.5, linecolor='white',
        cbar=False, vmin=0, vmax=2,
    )

    # Replace numeric annotations with text labels
    for text in ax.texts:
        val = int(text.get_text())
        text.set_text(["Closed", "Low Cap", "High Cap"][val])
        text.set_fontsize(9)
        text.set_fontweight('bold')
        text.set_color('white')

    ax.set_title('Plant Open/Close Decisions by Scenario',
                 fontsize=13, fontweight='bold', pad=12)
    ax.set_xlabel('')
    ax.set_ylabel('')
    ax.tick_params(axis='x', rotation=20)
    ax.tick_params(axis='y', rotation=0)

    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches='tight')
    plt.close()
    print(f"  📊 Saved: {output_path}")


def plot_sensitivity_curve(df_sensitivity, output_path="charts/sensitivity_curve.png"):
    """Line chart showing total cost vs fuel hike percentage."""
    os.makedirs("charts", exist_ok=True)

    fig, ax = plt.subplots(figsize=(10, 5))

    ax.plot(
        df_sensitivity["Fuel Hike (%)"],
        df_sensitivity["Total Cost (₹)"],
        marker='o', color='steelblue', linewidth=2.5, markersize=7,
    )

    # Annotate each point
    for _, row in df_sensitivity.iterrows():
        ax.annotate(
            f"₹{row['Total Cost (₹)']/1e6:.2f}M",
            xy=(row["Fuel Hike (%)"], row["Total Cost (₹)"]),
            xytext=(5, 8), textcoords='offset points',
            fontsize=8, color='navy',
        )

    ax.set_title('Total Cost Sensitivity to Fuel Price Hike',
                 fontsize=14, fontweight='bold', pad=12)
    ax.set_xlabel('Fuel Price Hike (%)', fontsize=12)
    ax.set_ylabel('Total Monthly Cost (₹)', fontsize=12)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(
        lambda v, _: f'₹{v/1e6:.1f}M'
    ))
    ax.grid(linestyle='--', alpha=0.5)

    plt.tight_layout()
    plt.savefig(output_path, dpi=150)
    plt.close()
    print(f"  📊 Saved: {output_path}")


def plot_scenario_cost_breakdown(all_results, output_path="charts/cost_breakdown.png"):
    """Stacked bar chart: fixed vs variable cost per scenario."""
    os.makedirs("charts", exist_ok=True)

    scenarios = [r["scenario"] for r in all_results]
    fixed_c   = [r["total_fixed"]    for r in all_results]
    variable_c = [r["total_variable"] for r in all_results]

    fig, ax = plt.subplots(figsize=(9, 5))

    bars1 = ax.bar(scenarios, fixed_c,    label='Fixed Cost',    color='steelblue')
    bars2 = ax.bar(scenarios, variable_c, label='Variable Cost', color='darkorange',
                   bottom=fixed_c)

    for bar, val in zip(bars1, fixed_c):
        ax.text(bar.get_x() + bar.get_width() / 2, val / 2,
                f'₹{val/1e6:.1f}M', ha='center', va='center',
                fontsize=9, fontweight='bold', color='white')

    for bar, fval, vval in zip(bars2, fixed_c, variable_c):
        ax.text(bar.get_x() + bar.get_width() / 2, fval + vval / 2,
                f'₹{vval/1e6:.1f}M', ha='center', va='center',
                fontsize=9, fontweight='bold', color='white')

    ax.set_title('Fixed vs Variable Cost Breakdown by Scenario',
                 fontsize=13, fontweight='bold', pad=12)
    ax.set_ylabel('Total Monthly Cost (₹)', fontsize=12)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(
        lambda v, _: f'₹{v/1e6:.1f}M'
    ))
    ax.legend(fontsize=10)
    ax.grid(axis='y', linestyle='--', alpha=0.5)

    plt.tight_layout()
    plt.savefig(output_path, dpi=150)
    plt.close()
    print(f"  📊 Saved: {output_path}")


# =============================================================================
# 7. EXCEL EXPORT
# =============================================================================

def export_to_excel(all_results, df_sensitivity, output_path="results/optimization_results.xlsx"):
    """Export all results to a formatted Excel workbook."""
    os.makedirs("results", exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:

        # ---- Summary Sheet ----
        summary_data = [{
            "Scenario":        r["scenario"],
            "Status":          r["status"],
            "Total Cost (₹)":  r["total_cost"],
            "Fixed Cost (₹)":  r["total_fixed"],
            "Variable Cost (₹)": r["total_variable"],
            "Plants Open":     int(
                r["df_capacity"]["Low_Cap_Open"].sum()
                + r["df_capacity"]["High_Cap_Open"].sum()
            ),
        } for r in all_results]

        df_summary = pd.DataFrame(summary_data)
        df_summary.to_excel(writer, sheet_name="Summary", index=False)

        # ---- One sheet per scenario ----
        for results in all_results:
            sheet_name = results["scenario"][:31]  # Excel sheet name limit

            results["df_capacity"].to_excel(
                writer, sheet_name=sheet_name, startrow=0
            )
            results["df_production"].to_excel(
                writer, sheet_name=sheet_name,
                startrow=len(results["df_capacity"]) + 3
            )

        # ---- Sensitivity Analysis Sheet ----
        df_sensitivity.to_excel(
            writer, sheet_name="Sensitivity Analysis", index=False
        )

    # ---- Apply basic formatting ----
    wb = load_workbook(output_path)

    header_fill   = PatternFill("solid", fgColor="1F4E79")
    header_font   = Font(color="FFFFFF", bold=True)
    header_align  = Alignment(horizontal="center")
    thin_border   = Border(
        bottom=Side(style='thin', color="AAAAAA")
    )

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for cell in ws[1]:
            if cell.value:
                cell.fill   = header_fill
                cell.font   = header_font
                cell.alignment = header_align
        for col in ws.columns:
            max_len = max(
                (len(str(c.value)) for c in col if c.value), default=10
            )
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 30)

    wb.save(output_path)
    print(f"  📁 Saved: {output_path}")


# =============================================================================
# 8. MAIN
# =============================================================================

def main():
    print("\n" + "=" * 60)
    print("  SUPPLY CHAIN OPTIMIZATION — FULL ANALYSIS")
    print("=" * 60)

    # Step 1: Validate inputs
    validate_inputs()

    # Step 2: Run all scenarios
    all_results = run_all_scenarios()

    # Step 3: Print results for each scenario
    for results in all_results:
        print_scenario_results(results)

    # Step 4: Sensitivity analysis
    print("\nRunning sensitivity analysis...")
    df_sensitivity = run_sensitivity_analysis(all_results[0])

    # Step 5: Generate charts
    print("\n" + "-" * 60)
    print("Generating charts...")
    plot_shipping_costs(all_results)
    plot_plant_heatmap(all_results)
    plot_sensitivity_curve(df_sensitivity)
    plot_scenario_cost_breakdown(all_results)

    # Step 6: Export to Excel
    print("\nExporting results to Excel...")
    export_to_excel(all_results, df_sensitivity)

    print("\n" + "=" * 60)
    print("  ✅ All done! Check the charts/ and results/ folders.")
    print("=" * 60)


if __name__ == "__main__":
    main()