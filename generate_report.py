
import sqlite3
import pandas as pd 
conn = sqlite3.connect( r"C:\Users\Rana Alzorgan\Desktop\Data Analysis\Data Analysis Task #8\store.db")
cursor = conn.cursor()

monthly_quantity_query = '''
                            SELECT strftime('%Y-%m',sale_date) AS month,
                                    SUM(quantity) AS total_quantity
                            FROM sales
                                GROUP BY month
                                ORDER BY month
                         '''

monthly_revenue_query = '''
                            SELECT strftime('%Y-%m',s.sale_date) AS month,
                                    SUM(p.price * s.quantity) AS total_revenue
                            FROM sales s
                            JOIN products p
                                    ON p.product_id = s.product_id
                                GROUP BY month
                                ORDER BY month
                        '''

category_revenue_query = '''
                            SELECT p.category,
                                    SUM(p.price * s.quantity) AS total_revenue
                            FROM sales s
                            JOIN products p
                                ON p.product_id = s.product_id
                                GROUP BY category
                                ORDER BY total_revenue DESC
                        '''

city_revenue_query = '''
                            SELECT s.city,
                                    SUM(p.price * s.quantity) AS total_revenue
                            FROM sales s
                            JOIN products p
                                ON p.product_id = s.product_id
                            GROUP BY city
                            ORDER BY total_revenue DESC
                    '''

top_product_by_city_query = ''' 
                                SELECT city,
                                    product_name,
                                    total_revenue
                                FROM(
                                    SELECT s.city,
                                        p.product_name,
                                        SUM(s.quantity * p.price) AS total_revenue,
                                        ROW_NUMBER() OVER (
                                                            PARTITION BY s.city 
                                                            ORDER BY SUM(s.quantity * p.price) DESC 
                                                        )AS row_num
                                        FROM sales s
                                        JOIN products p
                                            ON p.product_id = s.product_id
                                            GROUP BY s.city,p.product_name
                                    ) b
                                WHERE row_num = 1
                                ORDER BY city
                             '''


monthly_quantity_df = pd.read_sql_query(monthly_quantity_query,conn)
monthly_revenue_df = pd.read_sql_query(monthly_revenue_query,conn)
category_revenue_df = pd.read_sql_query(category_revenue_query,conn)
city_revenue_df = pd.read_sql_query(city_revenue_query,conn)
top_product_by_city_df = pd.read_sql_query(top_product_by_city_query,conn)

with pd.ExcelWriter('sales_report.xlsx', engine='openpyxl') as writer:
    monthly_quantity_df.to_excel(writer, sheet_name='Monthly Quantity', index=False)
    monthly_revenue_df.to_excel(writer, sheet_name='Monthly Revenue', index=False)
    category_revenue_df.to_excel(writer, sheet_name='Category Revenue', index=False)
    city_revenue_df.to_excel(writer, sheet_name='City Revenue', index=False)
    top_product_by_city_df.to_excel(writer, sheet_name='Top Product by City', index=False)

print(monthly_quantity_df)
print(monthly_revenue_df)
print(category_revenue_df)
print(city_revenue_df)
print(top_product_by_city_df)