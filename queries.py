get_all_manufacturers = """
                        SELECT *
                        FROM manufacturers \
                        """

get_all_car_models = """
                     SELECT CM.id, M.manufacturer_name, CM.model_name, CM.release_date
                     FROM car_models AS CM
                              JOIN manufacturers AS M ON CM.manufacturer_id = M.id \
                     """

get_all_suppliers = """
                    SELECT *
                    FROM suppliers \
                    """

get_all_detail_types = """
                       SELECT *
                       FROM detail_types \
                       """

get_all_employees = """
                    SELECT *
                    FROM employees \
                    """

get_all_customers = """
                    SELECT *
                    FROM customers \
                    """

get_all_details = """
                  SELECT D.id,
                         D.detail_name,
                         DT.detail_type_name,
                         CM.model_name,
                         S.supplier_name,
                         D.warranty,
                         D.price,
                         DS.status_name
                  FROM details as D
                           JOIN detail_types AS DT ON D.detail_type_id = DT.id
                           JOIN car_models AS CM ON D.car_model_id = CM.id
                           JOIN suppliers AS S ON D.supplier_id = S.id
                           JOIN detail_status AS DS ON D.status = DS.id
                  ORDER BY D.status DESC \
                  """

get_all_available_details = """
                            SELECT D.id,
                                   D.detail_name,
                                   DT.detail_type_name,
                                   CM.model_name,
                                   S.supplier_name,
                                   D.warranty,
                                   D.price,
                                   DS.status_name
                            FROM details as D
                                     JOIN detail_types AS DT ON D.detail_type_id = DT.id
                                     JOIN car_models AS CM ON D.car_model_id = CM.id
                                     JOIN suppliers AS S ON D.supplier_id = S.id
                                     JOIN detail_status AS DS ON D.status = DS.id
                            WHERE D.status = 1 \
                            """

get_all_details_by_price = """
                           SELECT D.id,
                                  D.detail_name,
                                  DT.detail_type_name,
                                  D.price
                           FROM details AS D
                                    JOIN detail_types DT on D.detail_type_id = DT.id
                           ORDER BY D.price DESC \
                           """

get_top_detail_by_price = """
                          SELECT D.id,
                                 D.detail_name,
                                 DT.detail_type_name,
                                 D.price
                          FROM details AS D
                                   JOIN detail_types AS DT ON D.detail_type_id = DT.id
                          ORDER BY D.price DESC
                          LIMIT 1 \
                          """


def get_all_details_by_search_input(input_value: str) -> str:
    return f"""SELECT D.id,
                         D.detail_name,
                         DT.detail_type_name,
                         CM.model_name,
                         S.supplier_name,
                         D.warranty,
                         D.price,
                         DS.status_name
                  FROM details as D
                           JOIN detail_types AS DT ON D.detail_type_id = DT.id
                           JOIN car_models AS CM ON D.car_model_id = CM.id
                           JOIN suppliers AS S ON D.supplier_id = S.id
                           JOIN detail_status AS DS ON D.status = DS.id
                WHERE D.detail_name LIKE '%{input_value}%'
                ORDER BY D.status DESC \
            """


def get_all_customs_by_period(begin_date: str, end_date: str) -> str:
    return f"""SELECT C.id,
                         C.date_of_delivery,
                         C.date_of_completion,
                         C.description,
                         E.employee_name,
                         CM.customer_name,
                         CS.status_name,
                         C.total_quantity,
                         C.detail_names,
                         C.total_earning
                  FROM customs AS C
                           JOIN employees AS E ON C.employee_id = E.id
                           JOIN customers AS CM ON C.customer_id = CM.id
                           JOIN custom_status AS CS ON C.status_id = CS.id
                 WHERE C.status_id = 2 AND C.date_of_completion >= '{begin_date}' AND C.date_of_completion <= '{end_date}'
                 ORDER BY C.status_id DESC \
"""


def get_total_earnings_by_period(begin_date: str, end_date: str) -> str:
    return f"""SELECT SUM(total_earning) AS summary_total_earning FROM customs WHERE status_id = 2 AND date_of_completion >= '{begin_date}' AND date_of_completion <= '{end_date}';"""


get_all_customs = """
                  SELECT C.id,
                         C.date_of_delivery,
                         C.date_of_completion,
                         C.description,
                         E.employee_name,
                         CM.customer_name,
                         CS.status_name,
                         C.total_quantity,
                         C.detail_names,
                         C.total_earning
                  FROM customs AS C
                           JOIN employees AS E ON C.employee_id = E.id
                           JOIN customers AS CM ON C.customer_id = CM.id
                           JOIN custom_status AS CS ON C.status_id = CS.id
                  ORDER BY C.status_id DESC \
                  """

get_all_sales = """
                SELECT SL.id,
                       C.description,
                       D.detail_name,
                       SL.quantity,
                       SL.price_at_order
                FROM sales AS SL
                         JOIN customs AS C ON C.id = SL.custom_id
                         JOIN details AS D ON D.id = SL.detail_id \
                """

get_all_preview_customs = """
                          SELECT C.description, CM.customer_name, C.date_of_delivery, CS.status_name
                          FROM customs AS C
                                   JOIN customers AS CM ON C.customer_id = CM.id
                                   JOIN custom_status AS CS ON C.status_id = CS.id
                          WHERE C.status_id == 1 \
                          """

get_current_manufacturer_names = """
                                 SELECT manufacturer_name
                                 FROM manufacturers \
                                 """

get_current_car_model_names = """
                              SELECT model_name
                              FROM car_models \
                              """

get_current_detail_type_names = """
                                SELECT detail_type_name
                                FROM detail_types \
                                """

get_current_supplier_names = """
                             SELECT supplier_name
                             FROM suppliers \
                             """

get_current_detail_names = """
                           SELECT detail_name
                           FROM details \
                           """

get_current_customs_descriptions = """
                                   SELECT description
                                   FROM customs \
                                   """

get_current_employee_names = """SELECT employee_name
                                FROM employees \
                             """

get_current_customer_names = """
                             SELECT customer_name
                             FROM customers \
                             """

get_current_employee_posts = """
                             SELECT employee_post
                             FROM employees \
                             """
