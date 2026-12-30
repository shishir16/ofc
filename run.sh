pip install google-cloud-bigquery pandas db-dtypes openpyxl
gcloud auth application-default login

python bq_metadata_to_excel.py --project my-gcp-project --dataset my_dataset