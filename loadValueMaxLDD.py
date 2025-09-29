import pandas as pd
from google.cloud import bigquery 

# TODO(developer): Set table_id to the ID of the table to create.
file_path = r"J:\Department\Specialty SBU\Strategy\Specialty Analytics\Ongoing\Value Max Quote Tool\Files to load\Value_Max_LDD.csv"

# Create a connection using the DSN
data = pd.read_csv(file_path)
df = pd.DataFrame(data)
df.rename(columns={'NDC': 'NDC','Name': 'Name','Brand Name': 'Brand_Name','Access': 'Access','LDD': 'LDD'}, inplace=True)
df['NDC'] = df['NDC'].astype(str)
df['NDC'] = df['NDC'].str.zfill(11)
print(df.head())

# Initialize a BigQuery client and set table_id
client = bigquery.Client("prod-edap-ws-ae")
table_id = "prod-edap-ws-ae.DL_Specialty.Value_Max_LDD"

# Define the schema for your table
schema = [
    bigquery.SchemaField("NDC", "STRING"),
    bigquery.SchemaField("Name", "STRING"),
    bigquery.SchemaField("Brand_Name", "STRING"),
    bigquery.SchemaField("Access", "STRING"),
    bigquery.SchemaField("LDD", "STRING"),
]

# Load query results directly into BigQuery with the specified schema
job_config = bigquery.LoadJobConfig(
    source_format=bigquery.SourceFormat.CSV,
    write_disposition=bigquery.WriteDisposition.WRITE_TRUNCATE,
    schema=schema,
)

# Load data from the DataFrame into BigQuery
query_job = client.load_table_from_dataframe(df, table_id, job_config=job_config)

# Waits for the job to complete.
query_job.result()  

table = client.get_table(table_id)  # Make an API request.
print(
    "Loaded {} rows and {} columns to {}".format(
        table.num_rows, len(table.schema), table_id
    )
)

table_ref = client.get_table(table_id)

# Add table description
table_ref.description = "Value_Max_LDD for Value Max Tool"
client.update_table(table_ref, ["description"])
