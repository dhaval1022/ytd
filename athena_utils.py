import os
from sqlalchemy.engine import create_engine
import pandas as pd

# It is strongly recommended to use environment variables for credentials
AWS_ACCESS_KEY_ID = os.environ.get('AWS_ACCESS_KEY_ID')
AWS_SECRET_ACCESS_KEY = os.environ.get('AWS_SECRET_ACCESS_KEY')
AWS_DEFAULT_REGION = os.environ.get('AWS_DEFAULT_REGION', 'ap-south-1')
AWS_BUCKET = os.environ.get('AWS_BUCKET', 'pipeline-mkart-db')
AWS_ATHENA_DB_NAME = os.environ.get('AWS_ATHENA_DB_NAME', 'medkart_reporting')
AWS_ATHENA_OUTPUT_FOLDER = os.environ.get('AWS_ATHENA_OUTPUT_FOLDER', 'output_query')


def execute_athena_query(query):
    """
    Executes a query on Amazon Athena using SQLAlchemy.

    :param query: The SQL query to execute.
    :return: A pandas DataFrame with the query results.
    """
    if not all([AWS_ACCESS_KEY_ID, AWS_SECRET_ACCESS_KEY]):
        raise ValueError("Missing required AWS configuration environment variables: AWS_ACCESS_KEY_ID, AWS_SECRET_ACCESS_KEY")

    connection_string = (
        f"awsathena+rest://{AWS_ACCESS_KEY_ID}:{AWS_SECRET_ACCESS_KEY}@"
        f"athena.{AWS_DEFAULT_REGION}.amazonaws.com:443/{AWS_ATHENA_DB_NAME}?"
        f"s3_staging_dir=s3://{AWS_BUCKET}/{AWS_ATHENA_OUTPUT_FOLDER}/"
    )
    engine = create_engine(connection_string)
    
    with engine.connect() as connection:
        return pd.read_sql(query, connection)