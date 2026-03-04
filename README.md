# 🏭 Supply Chain Optimization — Capacitated Plant Location Model

A Python-based **Mixed Integer Linear Programming (MILP)** model that optimizes
manufacturing plant locations and production allocation across Indian cities to
**minimize total monthly costs** (fixed + variable + freight).

Built using **PuLP**, **pandas**, **matplotlib**, and **seaborn**.

---

## 📌 Problem Statement

Given a set of candidate plant locations, demand centers, variable production
costs, freight costs, and fixed plant-opening costs — decide:

1. **Which plants to open** (and at what capacity — Low or High)?
2. **How much to ship from each plant to each demand city** to meet demand
   at minimum total cost?

---

## 🗂️ Project Structure

```
supply-chain-optimization/
│
├── data/
│   ├── variable_costs.xlsx     # Manufacturing cost per unit per city
│   ├── freight_costs.xlsx      # Shipping cost matrix (city × city)
│   ├── fixed_cost.xlsx         # Fixed cost to open Low/High capacity plant
│   ├── capacity.xlsx           # Max units per plant type per city
│   └── demand.xlsx             # Monthly demand per city
│
├── charts/
│   ├── shipping_costs.png      # Grouped bar chart — costs per hub per scenario
│   ├── plant_heatmap.png       # Heatmap — plant open/close decisions
│   ├── sensitivity_curve.png   # Line chart — cost vs fuel hike %
│   └── cost_breakdown.png      # Stacked bar — fixed vs variable cost
│
├── results/
│   └── optimization_results.xlsx  # Full results exported to Excel
│
├── main.py                     # Main optimization script
└── README.md
```

---

## ⚙️ Installation

```bash
# Clone the repo
git clone https://github.com/your-username/supply-chain-optimization.git
cd supply-chain-optimization

# Install dependencies
pip install pulp pandas matplotlib seaborn openpyxl jinja2
```

---

## 🚀 How to Run

```bash
python main.py
```

The script will:
- ✅ Validate all input Excel files
- 📦 Run the optimizer for 3 scenarios (Base, Fuel Hike, Container Crisis)
- 📊 Generate 4 charts saved to `charts/`
- 📁 Export all results to `results/optimization_results.xlsx`

---

## 📊 Scenarios

| Scenario           | Freight Multiplier | Description                              |
|--------------------|--------------------|------------------------------------------|
| Base Case          | ×1.0               | Normal operating conditions              |
| 20% Fuel Hike      | ×1.2               | Diesel prices rise by 20%                |
| Container Crisis   | ×5.0               | Severe shipping disruption (e.g. Covid)  |

---

## 📈 Results (Base Case)

| Location | Plant Type   | Units Shipped |
|----------|-------------|---------------|
| Bhopal   | High Cap ✅ | 105,000       |
| Mumbai   | Low Cap ✅  | 100,000       |
| Delhi    | Low Cap ✅  | 80,000        |
| Chennai  | Low Cap ✅  | 70,000        |
| Kolkata  | Low Cap ✅  | 60,000        |

> **Total Monthly Cost (Base Case): ₹10,651,500**

---

## 🔍 Sensitivity Analysis

The model runs across fuel hike percentages from 0% to 50% to show how
total cost responds to rising freight costs:

![Sensitivity Curve](charts/sensitivity_curve.png)

---

## 📉 Plant Decision Heatmap

Shows which plants are open (and at what capacity) under each scenario:

![Plant Heatmap](charts/plant_heatmap.png)

---

## 🛠️ Key Design Decisions

- **MILP formulation** using PuLP with CBC solver — guarantees global optimum
- **Scenario runner** allows plug-and-play freight multipliers for what-if analysis
- **Precise cost split** — fixed vs variable costs separated directly from the
  optimizer rather than estimated percentages
- **Input validation** catches missing/malformed files before the solver runs

---

## 📦 Dependencies

| Package    | Purpose                          |
|------------|----------------------------------|
| pulp       | Linear programming solver        |
| pandas     | Data loading and manipulation    |
| matplotlib | Charts and visualizations        |
| seaborn    | Heatmap visualization            |
| openpyxl   | Excel export with formatting     |
| jinja2     | Styled DataFrame formatting in Jupyter |

---

## 👤 Author

**Ritik Chauhan**  
Supply Chain & Operations Analytics
