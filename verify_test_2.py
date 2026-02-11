import pandas as pd
import sys

try:
    df = pd.read_excel('output_test_2.xlsx')
    
    # Check columns
    required_cols = ['Average', 'Turnover', 'Remarks']
    for col in required_cols:
        if col not in df.columns:
            print(f"FAILED: Column {col} missing")
            sys.exit(1)
            
    # Check Average (Ending Qty / 5)
    # A001: 110/5 = 22
    row0 = df[df['Inv Code'] == 'A001'].iloc[0]
    if not (21.99 < row0['Average'] < 22.01):
        print(f"FAILED: A001 Average expected 22, got {row0['Average']}")
        sys.exit(1)
        
    # Check Turnover
    # A001: 10 / (100+20) = 0.0833 (8.33%)
    if not (0.083 < row0['Turnover'] < 0.084):
        print(f"FAILED: A001 Turnover expected 0.0833, got {row0['Turnover']}")
        sys.exit(1)
        
    # Check Remarks
    if row0['Remarks'] != 'SLOW MOVING':
        print(f"FAILED: A001 Remarks expected SLOW MOVING, got {row0['Remarks']}")
        sys.exit(1)
        
    # Check Fast Moving (B001)
    # Turnover 0.5 >= 0.3
    row1 = df[df['Inv Code'] == 'B001'].iloc[0]
    if row1['Remarks'] != 'FAST MOVING':
        print(f"FAILED: B001 Remarks expected FAST MOVING, got {row1['Remarks']}")
        sys.exit(1)
        
    # Check Borderline Fast (C001)
    # Turnover 0.3 >= 0.3
    row2 = df[df['Inv Code'] == 'C001'].iloc[0]
    if row2['Remarks'] != 'FAST MOVING':
        print(f"FAILED: C001 Remarks expected FAST MOVING, got {row2['Remarks']}")
        sys.exit(1)
        
    print("SUCCESS: All checks passed!")
    
except Exception as e:
    print(f"ERROR: {e}")
    sys.exit(1)
