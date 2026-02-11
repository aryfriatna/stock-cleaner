import pandas as pd
import os

# Create dummy data
data = {
    'Inv Code': ['A001', 'B001', 'C001'],
    'Name': ['Product Slow', 'Product Fast', 'Product Borderline'],
    'Div': ['PSHOP', 'PSHOP', 'PSHOP'],
    'WH': ['GS', 'GS', 'GS'],
    'Unit': ['PCS', 'PCS', 'PCS'],
    'Beg. Qty': [100, 10, 100],
    'Beg. Value': [1000, 100, 1000],
    'Qty In': [20, 10, 0],
    'Value In': [200, 100, 0],
    'Qty Out': [10, 10, 30],  # A: 10/120=0.08 (Slow), B: 10/20=0.5 (Fast), C: 30/100=0.3 (Fast)
    'Value Out': [100, 100, 300],
    'End Qty': [110, 10, 70],
    'End Value.1': [1100, 100, 700]
}

df = pd.DataFrame(data)

# Save to Excel
output_path = 'dummy_test_2.xlsx'
df.to_excel(output_path, index=False)
print(f"Created {output_path}")
