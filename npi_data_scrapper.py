import requests
import pandas as pd

# Base API URL
API_URL = "https://npiregistry.cms.hhs.gov/api/?version=2.1"

# Parameters template
BASE_PARAMS = {
    "taxonomy_description": " ",  # Taxonomy filter (optional, but recommended)
    "limit": 200,  # Limit to 200 records per request
    "enumeration_type": "NPI-2"  # Filter for organizations (NPI-2)
}

# Helper function to fetch data
def fetch_data(offset):
    params = BASE_PARAMS.copy()
    params["skip"] = offset  # Adjust offset for pagination
    try:
        response = requests.get(API_URL, params=params)
        response.raise_for_status()  # Will raise HTTPError for bad responses
        return response.json()
    except requests.exceptions.RequestException as e:
        print(f"Error fetching data from NPI API: {e}")
        return None

# Helper function to clean and normalize results
def process_results(data, unique_npis):
    if "Errors" in data:
        print(f"API returned an error: {data['Errors']}")
        return [], unique_npis
    
    results = data.get("results", [])
    if not results:
        print("No more records found.")
        return [], unique_npis
    
    # Filter out duplicate NPIs
    new_results = [record for record in results if record.get("number") not in unique_npis]
    for record in new_results:
        unique_npis.add(record.get("number"))
    
    return new_results, unique_npis

# Function to process and save data to Excel (single sheet)
def save_data(df):
    # Drop unwanted columns
    columns_to_drop = ['created_epoch', 'enumeration_type', 'endpoints', 'practiceLocations', 'identifiers', 
                       'last_updated_epoch', 'other_names']
    df.drop(columns=columns_to_drop, inplace=True, errors='ignore')

    # Split 'basic' column into individual columns
    if 'basic' in df.columns:
        basic_df = pd.json_normalize(df['basic'])
        df = df.drop(columns=['basic']).reset_index(drop=True)
        df = pd.concat([df, basic_df], axis=1)

        # Drop additional specified columns after basic column processing
        columns_to_drop_after_basic = ['organizational_subpart', 'last_updated', 'status', 
                                       'authorized_official_title_or_position', 'authorized_official_name_prefix', 
                                       'authorized_official_name_suffix', 'authorized_official_credential', 
                                       'certification_date', 'parent_organization_legal_business_name']
        df.drop(columns=columns_to_drop_after_basic, inplace=True, errors='ignore')

    # Create a new column for the authorized official's full name
    if 'authorized_official_first_name' in df.columns and 'authorized_official_last_name' in df.columns:
        df['authorized_official_name'] = df['authorized_official_first_name'].fillna('') + ' ' + \
                                          df['authorized_official_last_name'].fillna('')
        df.drop(columns=['authorized_official_first_name', 'authorized_official_middle_name', 'authorized_official_last_name'], inplace=True)

    # Split address column into mailing and location if present
    if 'addresses' in df.columns:
        df = df.explode('addresses')  # Exploding the addresses to handle multiple entries
        address_df = pd.json_normalize(df['addresses'])
        df = df.drop(columns=['addresses']).reset_index(drop=True)
        merged_df = pd.concat([df.reset_index(drop=True), address_df.reset_index(drop=True)], axis=1)

        # Filter out rows with address_purpose "MAILING"
        filtered_df = merged_df[merged_df["address_purpose"] != "MAILING"]
        
        # Drop the specified columns related to addresses
        columns_to_drop_final = ['country_code', 'country_name', 'address_purpose', 'address_type', 
                                 'address_1', 'address_2', 'city', 'postal_code', 'fax_number']
        filtered_df = filtered_df.drop(columns=columns_to_drop_final, errors='ignore')

        # Now we add the unique taxonomy information to the final dataframe
        taxonomies_data = []
        for record in filtered_df.to_dict(orient="records"):
            taxonomies = record.get('taxonomies', [])
            if taxonomies:
                # Get the first taxonomy code and description
                first_taxonomy = taxonomies[0]
                taxonomy_code = first_taxonomy.get('code', '')
                taxonomy_desc = first_taxonomy.get('desc', '')
                # Add taxonomy information to the record (first taxonomy)
                record.update({
                    'taxonomy_code': taxonomy_code,
                    'taxonomy_description': taxonomy_desc
                })
            taxonomies_data.append(record)
        
        # Convert to DataFrame for final export
        final_df = pd.DataFrame(taxonomies_data)

        # Drop the 'taxonomies' column as it's no longer needed
        final_df.drop(columns=['taxonomies'], inplace=True, errors='ignore')

        # Save the final cleaned data to Excel in a single sheet
        final_df.to_excel('final_cleaned_data_single_sheet.xlsx', index=False)
        print(f"Saved {len(final_df)} records to 'final_cleaned_data_single_sheet.xlsx' successfully!")
    else:
        print("Address column not found in the data.")

# Main function to orchestrate the fetching and cleaning process
def main():
    all_results = []
    unique_npis = set()

    for i in range(6):  # Loop to make up to 6 requests
        data = fetch_data(i * 200)
        if data:
            new_results, unique_npis = process_results(data, unique_npis)
            if new_results:
                all_results.extend(new_results)
                print(f"Fetched and filtered {len(new_results)} unique records in request {i+1}.")
        else:
            break  # Stop if an error occurs in fetching data

    if all_results:
        # Convert to DataFrame
        df = pd.DataFrame(all_results)

        # Process and save data to Excel
        save_data(df)
    else:
        print("No records fetched from the API.")

# Run the main function
if __name__ == "__main__":
    main()
