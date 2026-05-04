from datetime import date
import  pandas as pd
from psycopg2 import sql
from sqlalchemy.engine import create_engine
from pathlib import Path
import openpyxl
from dotenv import load_dotenv
import os

load_dotenv()

product_query='''
    SELECT 
        ws_code,
        product_name,
        coalesce(combinations_string, '-') as combination,
        content as dosage_form,
        pu.package_size as pack_sizer
    FROM products p
    left join 
    product_units pu 
    on p.id=pu.product_id 
    where 
        p.deleted_at is null and pu.deleted_at is null
'''

product_pos_query='''
    SELECT 
        ws_code, 
        product_name,
        coalesce(combinations_string, '-') as combination,
        dosage_form ,
        package_size as pack_sizer 
    FROM products 
    where 
        deleted_at is null
'''

def query_database(db_type, query, **kwargs):
    if db_type.lower() == "postgres":
        import psycopg2
        try:
            conn = psycopg2.connect(
                dbname=kwargs.get("dbname"),
                host=kwargs.get("host"),
                user=kwargs.get("user"),
                password=kwargs.get("password"),
                port=kwargs.get("port", 5432)
            )
            df = pd.read_sql(query, conn)
            return df
        except Exception as e:
            print("PostgreSQL Error:", e)
            return pd.DataFrame()
        finally:
            if 'conn' in locals() and conn is not None:
                conn.close()

    elif db_type.lower() == "athena":
        try:

            aws_access_key = os.getenv('AWS_ACCESS_KEY_ID')
            aws_secret_key = os.getenv('AWS_SECRET_ACCESS_KEY')
            region = os.getenv('AWS_DEFAULT_REGION')
            db_name = os.getenv('AWS_ATHENA_DB_NAME')
            output = os.getenv('AWS_ATHENA_OUTPUT_FOLDER')
            bucket = os.getenv('AWS_BUCKET')

            sqlalchemy_url = (
                f"awsathena+rest://{aws_access_key}:{aws_secret_key}"
                f"@athena.{region}.amazonaws.com/{db_name}"
                f"?s3_staging_dir=s3://{bucket}/{output}/&work_group=primary"
            )
                
            sqlalchemy_engine = create_engine(sqlalchemy_url)
            conn = sqlalchemy_engine.connect()

            df = pd.read_sql(query, conn)
            return df
        except Exception as e:
            print("Athena Error:", e)
            return pd.DataFrame()
        pass

    else:
        raise ValueError("Unsupported db_type. Use 'postgres' or 'athena'.")

def sort_date(df,first_col):
    date_col=sorted(        
        [col for col in df.columns if col not in first_col],
        key=lambda x: (isinstance(x, str), x)
    )
    return date_col

def process_ytd(products_df,sales_df):
    
    sales_df_1 = sales_df.groupby(
        ['product_code','invoice_month'], 
        as_index=False
    ).agg(
        total_quantity=('total_quantity','sum'),
        total_invoice=('invoice_amount','sum')
    )
    
    
    #-------------------------process product qty------------------------
    product_qty_sheet_df=read_excel_sheet('ytd.xlsx', 'products-Qty')
    product_qty_sheet_df=product_qty_sheet_df.drop(columns=['product_name','combination','dosage_form','pack_sizer'], inplace=False)
    
    product_qty_df = sales_df_1[['product_code','invoice_month','total_quantity']]

    # convert Period[M] → Timestamp (first day of month)
    product_qty_df['invoice_month'] = product_qty_df['invoice_month'].dt.to_timestamp()

    product_qty_df = product_qty_df.pivot(
        index='product_code',
        columns='invoice_month',
        values='total_quantity'
    ).reset_index().rename(columns={'product_code':'ws_code'})
    
    product_qty_sheet_df = product_qty_sheet_df.merge(
        product_qty_df,
        on='ws_code',
        how='outer',
        suffixes=('_old', '')
    )
    
    product_qty_sheet_df = product_qty_sheet_df.drop(
        columns=[c for c in product_qty_sheet_df.columns if isinstance(c, str) and c.endswith('_old')]
    )
    
    product_qty_sheet_df=product_qty_sheet_df.merge(
        products_df,
        how='left',
        left_on='ws_code',
        right_on='ws_code' ,
    )
    
    first_cols = ['ws_code', 'product_name', 'combination', 'dosage_form', 'pack_sizer']
    other_cols = [col for col in product_qty_sheet_df.columns if col not in first_cols]

    new_col_mapping = {}
    for col in other_cols:
        try:
            new_col_mapping[col] = pd.to_datetime(col)
        except Exception:
            new_col_mapping[col] = col

    product_qty_sheet_df = product_qty_sheet_df.rename(columns=new_col_mapping)
    date_cols_sorted = sort_date(product_qty_sheet_df,first_cols)
    product_qty_sheet_df = product_qty_sheet_df[first_cols + date_cols_sorted]    
    
    combination_qty_df = (
        product_qty_sheet_df
        .drop(columns=['ws_code', 'product_name', 'dosage_form', 'pack_sizer'])
        .groupby('combination', as_index=False)
        .sum()
    )
    
    #-------------------------product sales------------------------
    product_sales_sheet_df=read_excel_sheet('ytd.xlsx', 'products-Sales')
    product_sales_sheet_df=product_sales_sheet_df.drop(columns=['product_name','combination'], inplace=False)
    product_sales_df=sales_df_1[['product_code','invoice_month','total_invoice']]
    product_sales_df['invoice_month'] = product_sales_df['invoice_month'].dt.to_timestamp()
    
    product_sales_df = product_sales_df.pivot(
        index='product_code', 
        columns='invoice_month', 
        values='total_invoice'
    ).reset_index().rename(columns={'product_code':'ws_code'})
    
    product_sales_sheet_df = product_sales_sheet_df.merge(
        product_sales_df,
        left_on='ws_code',
        right_on='ws_code',
        how='outer',
        suffixes=('_old', '')
    )
    
    product_sales_sheet_df = product_sales_sheet_df.drop(
        columns=[c for c in product_sales_sheet_df.columns if isinstance(c, str) and c.endswith('_old')]
    )
    
    product_sales_sheet_df=product_sales_sheet_df.merge(
        products_df,
        how='left',
        left_on='ws_code',
        right_on='ws_code' ,
    ).drop(columns=['dosage_form','pack_sizer'])
    
    first_cols = ['ws_code', 'product_name', 'combination']
    other_cols = [col for col in product_sales_sheet_df.columns if col not in first_cols]
    
    new_col_mapping = {}
    for col in other_cols:
        try:
            new_col_mapping[col] = pd.to_datetime(col)
        except Exception:
            new_col_mapping[col] = col
    product_sales_sheet_df = product_sales_sheet_df.rename(columns=new_col_mapping)
    
    date_cols_sorted = sort_date(product_sales_sheet_df,first_cols)
    product_sales_sheet_df = product_sales_sheet_df[first_cols + date_cols_sorted]
    combination_sales_df=product_sales_sheet_df.drop(columns=['ws_code', 'product_name']).groupby('combination', as_index=False).sum()
    
    #---------------------------process product tab qty------------------------
    product_tab_qty_sheet_df=read_excel_sheet('ytd.xlsx', 'product-tab-qty')
    product_tab_qty_sheet_df=product_tab_qty_sheet_df.drop(columns=['product_name','combination','dosage_form','pack_sizer'], inplace=False)    
    
    sales_df_tab_capsule=sales_df.merge(
        products_df,
        how='left',
        left_on='product_code',
        right_on='ws_code'
    )
    
    sales_tab_cap=sales_df_tab_capsule[sales_df_tab_capsule['dosage_form'].isin(['TABLET','CAPSULE'])]
    
    sales_tab_cap['total_quantity'] = pd.to_numeric(sales_tab_cap['total_quantity'], errors='coerce').fillna(0).astype(int)
    sales_tab_cap['pack_sizer']   = pd.to_numeric(sales_tab_cap['pack_sizer'],   errors='coerce').fillna(0).astype(int)
    
    sales_tab_cap['total_tab_qty'] = sales_tab_cap['total_quantity'] * sales_tab_cap['pack_sizer']
    
    sales_tab_cap = sales_tab_cap.groupby(
        ['product_code','invoice_month'], 
        as_index=False
    ).agg(
        total_tab_qty=('total_tab_qty','sum')
    )
    product_tab_qty_df=sales_tab_cap[['product_code','invoice_month','total_tab_qty']]
    
    product_tab_qty_df['invoice_month'] = product_tab_qty_df['invoice_month'].dt.to_timestamp()
    
    product_tab_qty_df = product_tab_qty_df.pivot(
        index='product_code', 
        columns='invoice_month', 
        values='total_tab_qty'
    ).reset_index().rename(columns={'product_code':'ws_code'})
    
    product_tab_qty_sheet_df = product_tab_qty_sheet_df.merge(
        product_tab_qty_df,
        left_on='ws_code',
        right_on='ws_code',
        how='outer',
        suffixes=('_old', '')
    )
    
    product_tab_qty_sheet_df = product_tab_qty_sheet_df.drop(
        columns=[c for c in product_tab_qty_sheet_df.columns if isinstance(c, str) and c.endswith('_old')]
    )
    
    product_tab_qty_sheet_df=product_tab_qty_sheet_df.merge(
        products_df,
        how='left',
        left_on='ws_code',
        right_on='ws_code' ,
    )
    
    first_cols = ['ws_code', 'product_name', 'combination', 'dosage_form', 'pack_sizer']
    other_cols = [col for col in product_tab_qty_sheet_df.columns if col not in first_cols]
    new_col_mapping = {}
    for col in other_cols:
        try:
            new_col_mapping[col] = pd.to_datetime(col)
        except Exception:
            new_col_mapping[col] = col
    product_tab_qty_sheet_df = product_tab_qty_sheet_df.rename(columns=new_col_mapping)
    
    date_cols_sorted = sort_date(product_tab_qty_sheet_df,first_cols)
    product_tab_qty_sheet_df = product_tab_qty_sheet_df[first_cols + date_cols_sorted]
    
    combination_tab_qty_df=product_tab_qty_sheet_df.drop(columns=['ws_code', 'product_name', 'dosage_form', 'pack_sizer']).groupby('combination', as_index=False).sum()
    
    #---------------------------save to excel sheet------------------------
    
    save_to_excel_sheet(product_qty_sheet_df, 'ytd.xlsx', 'products-Qty')
    save_to_excel_sheet(product_sales_sheet_df, 'ytd.xlsx', 'products-Sales')
    save_to_excel_sheet(product_tab_qty_sheet_df, 'ytd.xlsx', 'product-tab-qty')
    
    save_to_excel_sheet(combination_qty_df, 'ytd.xlsx', 'combination_Qty')
    save_to_excel_sheet(combination_sales_df, 'ytd.xlsx', 'combination-Sale')
    save_to_excel_sheet(combination_tab_qty_df, 'ytd.xlsx', 'combination_Qty_Tab')    


def read_excel_sheet(file_path, sheet_name):
    try:
        df = pd.read_excel(file_path, sheet_name=sheet_name, engine='openpyxl')
        return df
    except FileNotFoundError:
        print(f"Error: File not found: {file_path}")
        raise FileNotFoundError
    except ValueError:
        print(f"Error: Sheet {sheet_name} not found in {file_path}")
        raise ValueError
    except Exception as e:
        print(f"Error reading Excel sheet: {e}")
        raise e


def save_to_excel_sheet(df, file_path, sheet_name):
    if Path(file_path).exists():
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df.to_excel(writer, sheet_name=sheet_name, index=False)
    else:
        with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Sheet '{sheet_name}' saved successfully in '{file_path}'!")

def main(year, months):   
    if '' in  months or  year=='':
        print("Current month and year will be used as default.")
        sales_query = '''
            SELECT 
                product_code,
                invoice_date, 
                invoice_amount, 
                total_quantity,
                product_name AS product_name_sales
            FROM 
                product_sales
            WHERE 
                invoice_date >= date_trunc('month', current_date)
                AND invoice_date <= current_date
                AND total_quantity > 0;
        '''
    elif not year:
        print("Current year will be used as default.")
        validate_months = []
        for m in months:
            if not (1 <= int(m) <= date.today().month):
                validate_months.append(m)
        if validate_months:
            print(f"Invalid month(s) given month should be between 1 to {date.today().month} for the year {date.today().year}: {', '.join(validate_months)}")
            return
        month_conditions = []
        for m in months:
            month_conditions.append(f"EXTRACT(MONTH FROM invoice_date) = {m}")
        
        months_where_clause = " OR ".join(month_conditions)

        sales_query = f'''
            SELECT 
                product_code,
                invoice_date, 
                invoice_amount, 
                total_quantity,
                product_name AS product_name_sales
            FROM product_sales
            WHERE ({months_where_clause})
            AND EXTRACT(YEAR FROM invoice_date) = EXTRACT(YEAR FROM CURRENT_DATE)
            AND total_quantity > 0 and ws_store_id<>107;
        '''
    elif months[0]=='':
        if int(year) > date.today().year and int(year) < 2000:
            print(f"Invalid year given year should be less than or equal to current year: {date.today().year}")
            return
        print("All months will be included for the year.")
        sales_query = f'''
            SELECT 
                product_code,
                invoice_date, 
                invoice_amount, 
                total_quantity,
                product_name AS product_name_sales
            FROM product_sales
            WHERE EXTRACT(YEAR FROM invoice_date) = {year}
            AND total_quantity > 0;
        '''
    else:
        if int(year) > date.today().year and int(year) < 2000:
            print(f"Invalid year given year should be less than or equal to current year: {date.today().year}")
            return
        validate_months = []
        for m in months:
            if not (1 <= int(m) <= 12):
                validate_months.append(m)
        if validate_months:
            print(f"Invalid month(s) given month should be between 1 to 12: {', '.join(validate_months)}")
            return
    
        year_int = int(year)
        months_int = [int(m) for m in months]

        # Build OR conditions for each month
        month_conditions = []
        for m in months_int:
            start_date = f"{year_int}-{m:02d}-01"
            if m == 12:
                end_date = f"{year_int+1}-01-01"
            else:
                end_date = f"{year_int}-{m+1:02d}-01"
            month_conditions.append(f"invoice_date >= date'{start_date}' AND invoice_date < date'{end_date}' ")
        
        months_where_clause = " OR ".join(month_conditions)

        sales_query = f'''
            SELECT 
                product_code,
                invoice_date, 
                invoice_amount, 
                total_quantity,
                product_name AS product_name_sales
            FROM product_sales
            WHERE ({months_where_clause})
            AND total_quantity > 0;
        '''
    df = query_database(
        db_type="athena",
        query=sales_query,
        aws_access_key_id=os.getenv("AWS_ACCESS_KEY_ID"),
        aws_secret_access_key=os.getenv("AWS_SECRET_ACCESS_KEY"),
        s3_staging_dir=os.getenv("AWS_ATHENA_OUTPUT_FOLDER"),
        region_name=os.getenv("AWS_DEFAULT_REGION"),
        db_name=os.getenv("AWS_ATHENA_DB_NAME")
    )    
    print(df)
    
    products_df = query_database(
        db_type="postgres",
        query=product_query,
        dbname=os.getenv("WMS_DB_DATABASE"),
        host=os.getenv("WMS_DB_HOST"),
        user=os.getenv("WMS_DB_USER"),
        password=os.getenv("WMS_DB_PASSWORD"),
        port=os.getenv("WMS_DB_PORT")
    )
    
    product_pos_df=query_database(
        db_type="postgres",
        query=product_pos_query,
        dbname=os.getenv("POS_DB_DATABASE"),
        host=os.getenv("POS_DB_HOST"),
        user=os.getenv("POS_DB_USERNAME"),
        password=os.getenv("POS_DB_PASSWORD"),
        port=os.getenv("POS_DB_PORT")
    )
    
    products_df = pd.concat([products_df,product_pos_df])
    products_df = products_df.drop_duplicates(subset=['ws_code'])

    df['invoice_month'] = (
        pd.to_datetime(df['invoice_date'])
        .dt.to_period('M')
    )
    
    
    # process_ytd(products_df.copy(),filtered_df.copy(),product_pos_df.copy())
    process_ytd(products_df,df)

if __name__ == "__main__":
    year=input("Enter year : ")
    months=input("Enter months (comma-separated): ").split(',')
    main(year, months)