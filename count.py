# count.py
import pandas as pd

# Function to categorize the cost
def categorize(row):
    if 0 <= row['mr_tot_est_cost'] <= 1:
        return '0 - 1'
    elif 2 <= row['mr_tot_est_cost'] <= 100000:
        return '2 - 100.000'
    elif 100001 <= row['mr_tot_est_cost'] <= 500000:
        return '100.001 - 500.000'
    elif 500001 <= row['mr_tot_est_cost'] <= 1000000:
        return '500.001 - 1.000.000'
    elif 1000001 <= row['mr_tot_est_cost'] <= 5000000:
        return '1.000.001 - 5.000.000'
    elif 5000001 <= row['mr_tot_est_cost'] <= 10000000:
        return '5.000.001 - 10.000.000'
    elif 10000001 <= row['mr_tot_est_cost'] <= 50000000:
        return '10.000.001 - 50.000.000'
    else:
        return 'Diatas 50.000.001'

# Function to process the uploaded DataFrame
def process_data(df):
    # Ensure necessary columns exist
    if 'mr_number' not in df.columns or 'mr_tot_est_cost' not in df.columns:
        raise ValueError("The file must contain 'mr_number' and 'mr_tot_est_cost' columns.")
    
    # Remove duplicates and sum 'mr_tot_est_cost' for same 'mr_number'
    df_unique = df.groupby('mr_number', as_index=False)['mr_tot_est_cost'].sum()

    # Apply categorization function
    df_unique['category'] = df_unique.apply(categorize, axis=1)

    # Count occurrences of each category
    category_counts = df_unique['category'].value_counts().reset_index()
    category_counts.columns = ['MR Cost', 'Count']  # Rename the 'Category' column to 'MR Cost'

    # Sort categories by cost range order
    category_order = [
        '0 - 1',
        '2 - 100.000',
        '100.001 - 500.000',
        '500.001 - 1.000.000',
        '1.000.001 - 5.000.000',
        '5.000.001 - 10.000.000',
        '10.000.001 - 50.000.000',
        'Diatas 50.000.001'
    ]

    # Reorder the dataframe based on the predefined category order
    category_counts['MR Cost'] = pd.Categorical(category_counts['MR Cost'], categories=category_order, ordered=True)
    category_counts = category_counts.sort_values('MR Cost')

    return category_counts
