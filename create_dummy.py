import pandas as pd
import os

# Create dummy data
data = {
    'Inv Code': ['A001', 'A002', 'B001'],
    'Name': ['Product A', 'Product B', 'Product C'],
    'Div': ['PSHOP', 'PSHOP', 'PSHOP'],
    'WH': ['GS', 'GS', 'GGS'],
    'Unit': ['PCS', 'PCS', 'PCS'],
    'Beg. Qty': [100, 50, 0],
    'Beg. Value': [1000, 500, 0],
    'Qty In': [20, 10, 100],
    'Value In': [200, 100, 1000],
    'Qty Out': [30, 5, 20],
    'Value Out': [300, 50, 200],
    'End Qty': [90, 55, 80],
    'End Value.1': [900, 550, 800]
}

df = pd.DataFrame(data)

# Save to Excel
output_path = 'dummy_test.xlsx'
df.to_excel(output_path, index=False)
print(f"Created {output_path}")
