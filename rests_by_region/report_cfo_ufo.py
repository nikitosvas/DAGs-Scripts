# Скрипт обезличен


import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string
import os
from datetime import date, datetime, timedelta
from clickhouse_driver import Client

client = Client(
    host=os.getenv("CH_HOST"),
    user=os.getenv("CH_USER"),
    password=os.getenv("CH_PASSWORD")
)

# ==============================
# QUERY 1 — Остатки (общий лист)
# ==============================

QUERY_REPORT_REGION_B_RESTS_GENERAL = '''
-- Выгрузка по REGION_B остатки НА ОБЩИЙ ЛИСТ
WITH
(
    '{end_date}' AS END_DATE
),

-- Остатки на дату
RESTS AS 
(
    SELECT 
        DDATE,
        PRODUCT_ID,
        ROUND(SUM(STOCK_QTY), 0) AS STOCK_QTY,
        ROUND(SUM(STOCK_VALUE), 0) AS STOCK_VALUE,

        ROUND(
            sumIf(STOCK_QTY, PRODUCT_GROUP_ID IN (1,2,3,4,5)), 
            0
        ) AS STOCK_QTY_KEY_GROUPS,

        ROUND(
            sumIf(RESERVE_QTY, PRODUCT_GROUP_ID IN (1,2,3,4,5)), 
            0
        ) AS RESERVE_QTY_KEY_GROUPS,

        maxIf(STOCK_DAYS, PRODUCT_GROUP_ID IN (1,2,3,4,5)) AS MAX_STOCK_DAYS,
        minIf(STOCK_DAYS, PRODUCT_GROUP_ID IN (1,2,3,4,5)) AS MIN_STOCK_DAYS

    FROM dwh.sales_inventory_fact
    WHERE REGION_CODE = 'REGION_B'
      AND DDATE = END_DATE
    GROUP BY 1,2
),

-- Дефектура
DEFECT_LIST AS
(
    SELECT 
        PRODUCT_GROUP_CODE,
        DEFECT_FLAG
    FROM dwh.defect_registry
    WHERE CREATE_DATE = END_DATE
),

-- Справочник товаров
PRODUCTS AS 
(
    SELECT
        PRODUCT_ID,
        PRODUCT_GROUP_CODE,
        PRODUCT_NAME,
        MANUFACTURER_NAME,
        CATEGORY_NAME,
        SUBCATEGORY_NAME,
        PRICE_SEGMENT,
        BUSINESS_UNIT,
        OWN_BRAND_FLAG
    FROM dwh.products_dim
),

-- Буфер
BUFFER AS
(
    SELECT
        DDATE,
        PRODUCT_GROUP_CODE,
        BUFFER_REGION_A,
        BUFFER_REGION_B
    FROM dwh.buffer_stock
    WHERE DDATE BETWEEN toDate(END_DATE) - 4 AND END_DATE
),

-- Продажи
SALES AS 
(
    SELECT 
        PRODUCT_ID,

        SUM(
            IF(
                SALES_CHANNEL IN ('CHANNEL_A','CHANNEL_B'),
                SALES_QTY,
                0
            )
        ) AS SALES_QTY_TOTAL,

        SUM(
            IF(
                SALES_CHANNEL IN ('CHANNEL_A','CHANNEL_B'),
                SALES_VALUE,
                0
            )
        ) AS SALES_VALUE_TOTAL,

        SUM(
            IF(
                SALES_CHANNEL IN ('CHANNEL_A','CHANNEL_B'),
                PROFIT_VALUE,
                0
            )
        ) AS PROFIT_TOTAL

    FROM dwh.sales_fact
    WHERE DDATE BETWEEN toDate(END_DATE) - 30 AND END_DATE
    GROUP BY 1
),

-- ABC
SHARE AS 
(
	SELECT
		*,
		SALES_QTY_TOTAL / SUM(SALES_QTY_TOTAL) OVER() AS SHARE_QTY,
		SALES_VALUE_TOTAL / SUM(SALES_VALUE_TOTAL) OVER() AS SHARE_VALUE,
		PROFIT_TOTAL / SUM(PROFIT_TOTAL) OVER() AS SHARE_PROFIT
	FROM SALES
),

ABC AS 
(
	SELECT 
		*,
		sum(SHARE_QTY) OVER (ORDER BY SALES_QTY_TOTAL DESC) AS CUM_QTY,
        sum(SHARE_VALUE) OVER (ORDER BY SALES_VALUE_TOTAL DESC) AS CUM_VALUE,
        sum(SHARE_PROFIT) OVER (ORDER BY PROFIT_TOTAL DESC) AS CUM_PROFIT,

        CASE 
            WHEN CUM_QTY <= 0.8 THEN 'A'
            WHEN CUM_QTY <= 0.95 THEN 'B'
            ELSE 'C'
        END AS ABC_QTY,

        CASE 
            WHEN CUM_VALUE <= 0.8 THEN 'A'
            WHEN CUM_VALUE <= 0.95 THEN 'B'
            ELSE 'C'
        END AS ABC_VALUE,

        CASE 
            WHEN CUM_PROFIT <= 0.8 THEN 'A'
            WHEN CUM_PROFIT <= 0.95 THEN 'B'
            ELSE 'C'
        END AS ABC_PROFIT

	FROM SHARE
)

SELECT 
	p.PRODUCT_ID,
	p.PRODUCT_NAME,
	p.MANUFACTURER_NAME,
	p.CATEGORY_NAME,
	p.PRICE_SEGMENT,

	r.STOCK_QTY,
	r.STOCK_VALUE,

	d.DEFECT_FLAG,

	a.ABC_QTY,
	a.ABC_VALUE,
	a.ABC_PROFIT

FROM RESTS r
LEFT JOIN PRODUCTS p ON p.PRODUCT_ID = r.PRODUCT_ID
LEFT JOIN ABC a ON a.PRODUCT_ID = r.PRODUCT_ID
LEFT JOIN DEFECT_LIST d ON d.PRODUCT_GROUP_CODE = p.PRODUCT_GROUP_CODE
'''

QUERY_RESTS_BY_PRODUCT_GROUP = '''
WITH
(
    '{end_date}' AS END_DATE
)
SELECT 
    PRODUCT_GROUP_LABEL,
    SUM(STOCK_VALUE) AS STOCK_VALUE
FROM
    dwh.sales_inventory_fact sif
LEFT JOIN
    dwh.product_groups_dim pg 
        ON pg.PRODUCT_GROUP_ID = sif.PRODUCT_GROUP_ID
WHERE 
    DDATE = END_DATE
    AND 
    REGION_CODE = 'REGION_B'
GROUP BY 
    1
'''

QUERY_RESTS_SALES_CO_GROUPS_REGION_B = '''
WITH
(
'{end_date}' AS END_DATE
),

/* Остатки по товарным группам */
RESTS AS 
(
    SELECT
        PRODUCT_GROUP_NAME,

        -- Остатки на 1 день текущего месяца
        sumIf(
            STOCK_VALUE,
            DDATE = toStartOfMonth(toDate(END_DATE)) 
            AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
        ) AS STOCK_VALUE_FIRST_MONTH_DATE,

        -- Количество уникальных SKU на 1 день месяца
        countIf(
            DISTINCT PRODUCT_ID, 
            DDATE = toStartOfMonth(toDate(END_DATE)) 
            AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
        ) AS SKU_COUNT_FIRST_MONTH_DATE,

        -- Остатки на текущую дату
        sumIf(
            STOCK_VALUE,
            DDATE = toDate(END_DATE) 
            AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
        ) AS STOCK_VALUE_CURRENT_DATE,

        -- Количество SKU на текущую дату
        countIf(
            DISTINCT PRODUCT_ID, 
            DDATE = toDate(END_DATE) 
            AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
        ) AS SKU_COUNT_CURRENT_DATE

    FROM
        dwh.sales_inventory_fact sif
    LEFT JOIN
        dwh.product_dim pd 
            ON pd.PRODUCT_ID = sif.PRODUCT_ID

    WHERE
        DDATE BETWEEN toDate(END_DATE) - 32 AND END_DATE
        AND REGION_CODE = 'REGION_B'
        AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)

    GROUP BY 
        1
),

/* Продажи и прибыль */
SALES AS 
(
SELECT 
    PRODUCT_GROUP_NAME,

    -- Продажи за прошлый месяц
    sumIf(
        SALES_AMOUNT,
        DDATE BETWEEN 
            toStartOfMonth(toDate(END_DATE) - toIntervalMonth(1)) 
            AND 
            toLastDayOfMonth(toDate(END_DATE) - toIntervalMonth(1))
        AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
    ) AS SALES_AMOUNT_PREV_MONTH,

    -- Продажи с начала текущего месяца
    sumIf(
        SALES_AMOUNT,
        DDATE BETWEEN 
            toStartOfMonth(toDate(END_DATE)) 
            AND 
            toDate(END_DATE)
        AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
    ) AS SALES_AMOUNT_CURRENT_DATE,

    -- Прибыль за прошлый месяц
    sumIf(
        PROFIT_AMOUNT,
        DDATE BETWEEN 
            toStartOfMonth(toDate(END_DATE) - toIntervalMonth(1)) 
            AND 
            toLastDayOfMonth(toDate(END_DATE) - toIntervalMonth(1))
        AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
    ) AS PROFIT_AMOUNT_PREV_MONTH,

    -- Прибыль с начала текущего месяца
    sumIf(
        PROFIT_AMOUNT,
        DDATE BETWEEN 
            toStartOfMonth(toDate(END_DATE)) 
            AND 
            toDate(END_DATE)
        AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
    ) AS PROFIT_AMOUNT_CURRENT_DATE

FROM
    dwh.sales_fact sf
LEFT JOIN
    dwh.product_dim pd 
        ON pd.PRODUCT_ID = sf.PRODUCT_ID

WHERE 
    DDATE BETWEEN toDate(END_DATE) - 65 AND END_DATE
    AND PRODUCT_GROUP_ID IN (34, 32, 13, 29, 12, 11, 6, 72, 26)
    AND SALES_CHANNEL IN ('CHANNEL_X')

GROUP BY 
    1
)

SELECT
    r.PRODUCT_GROUP_NAME,

    -- Остатки
    r.STOCK_VALUE_FIRST_MONTH_DATE,
    r.SKU_COUNT_FIRST_MONTH_DATE,
    r.STOCK_VALUE_CURRENT_DATE,
    r.SKU_COUNT_CURRENT_DATE,

    -- Продажи
    s.SALES_AMOUNT_PREV_MONTH,
    s.SALES_AMOUNT_CURRENT_DATE,

    -- Прибыль
    s.PROFIT_AMOUNT_PREV_MONTH,
    s.PROFIT_AMOUNT_CURRENT_DATE

FROM 
    RESTS r
LEFT JOIN 
    SALES s 
        ON r.PRODUCT_GROUP_NAME = s.PRODUCT_GROUP_NAME

ORDER BY 
    r.STOCK_VALUE_FIRST_MONTH_DATE DESC
'''

QUERY_REPORT_REGION_A_STOCKS_GENERAL = '''
WITH
(
'{end_date}' AS END_DATE,
('-') AS SALES_CHANNEL_FILTER
),

/* Остатки */
RESTS AS 
(
    SELECT 
        DDATE,
        PRODUCT_ID,

        ROUND(SUM(STOCK_QTY), 0) AS STOCK_QTY_TOTAL,
        ROUND(SUM(RESERVE_QTY), 0) AS RESERVE_QTY_TOTAL,
        ROUND(SUM(STOCK_VALUE), 0) AS STOCK_VALUE_TOTAL,

        ROUND(
            sumIf(STOCK_QTY, PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)), 
            0
        ) AS STOCK_QTY_KEY_GROUPS,

        ROUND(
            sumIf(RESERVE_QTY, PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)), 
            0
        ) AS RESERVE_QTY_KEY_GROUPS,

        ROUND(
            sumIf(STOCK_VALUE, PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)), 
            0
        ) AS STOCK_VALUE_KEY_GROUPS,

        ROUND(sumIf(STOCK_VALUE, PRODUCT_GROUP_ID IN (32)), 0) AS STOCK_VALUE_GROUP_D,
        ROUND(sumIf(STOCK_VALUE, PRODUCT_GROUP_ID IN (76)), 0) AS STOCK_VALUE_GROUP_X,
        ROUND(sumIf(STOCK_VALUE, PRODUCT_GROUP_ID IN (13)), 0) AS STOCK_VALUE_GROUP_M,

        maxIf(STOCK_DAYS, PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)) AS MAX_STOCK_DAYS,
        minIf(STOCK_DAYS, PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)) AS MIN_STOCK_DAYS

    FROM
        dwh.sales_inventory_fact sif

    WHERE 
        REGION_CODE = 'REGION_A'
        AND DDATE = END_DATE
        AND WAREHOUSE_ID = 31

    GROUP BY 
        1, 2
),

/* Справочник товаров */
PRODUCTS AS 
(
    SELECT
        PRODUCT_ID,
        PRODUCT_SKU,
        PRODUCT_NAME,
        MANUFACTURER_NAME,
        BRAND_OWNER,
        BRAND,
        PRODUCT_GROUP_NAME,
        TOP_FLAG,
        PRIVATE_LABEL_FLAG,
        IF(COMMERCIAL_ASSORTMENT_FLAG = 'Yes', 1, 0) AS COMMERCIAL_ASSORTMENT
    FROM
        dwh.product_dim
),

/* Буфер */
BUFFER_TABLE AS
(
    SELECT
        DDATE,
        PRODUCT_SKU,
        BUFFER_REGION_A,
        BUFFER_REGION_B
    FROM
        dwh.inventory_buffer
    WHERE 
        DDATE BETWEEN toDate(END_DATE) - 4 AND END_DATE
),

/* Продажи */
SALES AS 
(
    SELECT 
        PRODUCT_ID,

        toFloat64(
            SUM(
                IF(
                    SALES_CHANNEL = 'RETAIL_CHAIN_A'
                    OR (
                        SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                        AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
                    ),
                    SALES_QTY,
                    0
                )
            )
        ) AS SALES_QTY_TOTAL,

        toFloat64(
            SUM(
                IF(
                    SALES_CHANNEL = 'RETAIL_CHAIN_A'
                    OR (
                        SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                        AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
                    ),
                    SALES_AMOUNT,
                    0
                )
            )
        ) AS SALES_AMOUNT_TOTAL,

        toFloat64(
            SUM(
                IF(
                    SALES_CHANNEL = 'RETAIL_CHAIN_A'
                    OR (
                        SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                        AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
                    ),
                    PROFIT_AMOUNT,
                    0
                )
            )
        ) AS PROFIT_TOTAL,

        ROUND(sumIf(SALES_QTY, SALES_CHANNEL = 'RETAIL_CHAIN_A'), 0) AS SALES_QTY_RETAIL,

        ROUND(
            sumIf(
                SALES_QTY,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ),
            0
        ) AS SALES_QTY_WHOLESALE,

        ROUND(
            sumIf(
                SALES_AMOUNT,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ),
            0
        ) AS SALES_AMOUNT_WHOLESALE,

        ROUND(
            sumIf(
                PROFIT_AMOUNT,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ),
            0
        ) AS PROFIT_WHOLESALE,

        ROUND(sumIf(SALES_QTY, SALES_CHANNEL = 'DISTRIBUTION'), 0) AS SALES_QTY_DISTR,
        ROUND(sumIf(SALES_AMOUNT, SALES_CHANNEL = 'DISTRIBUTION'), 0) AS SALES_AMOUNT_DISTR,
        ROUND(sumIf(PROFIT_AMOUNT, SALES_CHANNEL = 'DISTRIBUTION'), 0) AS PROFIT_DISTR,

        /* Последние 5 дней */
        ROUND(
            SUM(
                CASE 
                    WHEN SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                     AND DDATE BETWEEN max_date - 4 AND max_date 
                    THEN SALES_QTY ELSE 0 
                END
            ),
            0
        ) AS SALES_QTY_LAST_5D,

        ROUND(
            SUM(
                CASE 
                    WHEN SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                     AND DDATE BETWEEN max_date - 4 AND max_date 
                    THEN SALES_AMOUNT ELSE 0 
                END
            ),
            0
        ) AS SALES_AMOUNT_LAST_5D

    FROM
        dwh.sales_fact sf

    CROSS JOIN
    ( 
        SELECT MAX(DDATE) AS max_date
        FROM dwh.sales_fact
        WHERE DDATE BETWEEN toDate(END_DATE) - 4 AND END_DATE
    ) md

    WHERE 
        DDATE BETWEEN toDate(END_DATE) - 30 AND END_DATE
        AND WAREHOUSE_ID = 31

    GROUP BY 1
),

/* ABC */
SHARE_SALES AS 
(
    SELECT
        *,
        SALES_QTY_TOTAL / SUM(SALES_QTY_TOTAL) OVER() AS SHARE_QTY,
        SALES_AMOUNT_TOTAL / SUM(SALES_AMOUNT_TOTAL) OVER() AS SHARE_AMOUNT,
        PROFIT_TOTAL / SUM(PROFIT_TOTAL) OVER() AS SHARE_PROFIT
    FROM SALES
),

ABC AS 
(
    SELECT 
        *,
        sum(SHARE_QTY) OVER (ORDER BY SALES_QTY_TOTAL DESC, PRODUCT_ID) AS CUM_QTY,
        sum(SHARE_AMOUNT) OVER (ORDER BY SALES_AMOUNT_TOTAL DESC, PRODUCT_ID) AS CUM_AMOUNT,
        sum(SHARE_PROFIT) OVER (ORDER BY PROFIT_TOTAL DESC, PRODUCT_ID) AS CUM_PROFIT,

        CASE WHEN CUM_QTY <= 0.8 THEN 'A'
             WHEN CUM_QTY <= 0.95 THEN 'B'
             ELSE 'C' END AS ABC_QTY,

        CASE WHEN CUM_AMOUNT <= 0.8 THEN 'A'
             WHEN CUM_AMOUNT <= 0.95 THEN 'B'
             ELSE 'C' END AS ABC_AMOUNT,

        CASE WHEN CUM_PROFIT <= 0.8 THEN 'A'
             WHEN CUM_PROFIT <= 0.95 THEN 'B'
             ELSE 'C' END AS ABC_PROFIT
    FROM SHARE_SALES
)

SELECT 
    p.PRODUCT_ID,
    p.PRODUCT_SKU,
    p.PRODUCT_NAME,
    p.MANUFACTURER_NAME,
    p.BRAND_OWNER,
    p.PRODUCT_GROUP_NAME,
    p.TOP_FLAG,
    p.PRIVATE_LABEL_FLAG,

    COMMERCIAL_ASSORTMENT,
    BUFFER_REGION_A,

    STOCK_QTY_TOTAL,
    RESERVE_QTY_TOTAL,
    STOCK_VALUE_TOTAL,

    STOCK_QTY_KEY_GROUPS,
    RESERVE_QTY_KEY_GROUPS,
    STOCK_VALUE_KEY_GROUPS,

    STOCK_VALUE_GROUP_D,
    STOCK_VALUE_GROUP_X,
    STOCK_VALUE_GROUP_M,

    MAX_STOCK_DAYS,
    MIN_STOCK_DAYS,

    SALES_QTY_RETAIL,
    SALES_QTY_WHOLESALE,
    SALES_AMOUNT_WHOLESALE,
    PROFIT_WHOLESALE,

    SALES_QTY_DISTR,
    SALES_AMOUNT_DISTR,
    PROFIT_DISTR,

    SALES_QTY_LAST_5D,
    SALES_AMOUNT_LAST_5D,

    if(ABC_QTY = '', '-', ABC_QTY) AS ABC_QTY,
    if(ABC_AMOUNT = '', '-', ABC_AMOUNT) AS ABC_AMOUNT,
    if(ABC_PROFIT = '', '-', ABC_PROFIT) AS ABC_PROFIT

FROM RESTS r
LEFT JOIN PRODUCTS p ON p.PRODUCT_ID = r.PRODUCT_ID
LEFT JOIN BUFFER_TABLE b 
       ON b.DDATE = r.DDATE 
      AND b.PRODUCT_SKU = p.PRODUCT_SKU
LEFT JOIN ABC a ON a.PRODUCT_ID = r.PRODUCT_ID

WHERE STOCK_QTY_KEY_GROUPS != 0
'''

QUERY_STOCKS_SALES_BY_PRODUCT_GROUP = '''
-- ВЫГРУЗКА ОСТАТКИ ПО ГРУППАМ (ЛИСТ 3)
WITH
(
'{end_date}' AS END_DATE
),

/* Остатки по группам */
RESTS AS
(
    SELECT 
        PRODUCT_GROUP_NAME,

        SUM(sif.STOCK_VALUE) AS STOCK_VALUE_TOTAL

    FROM
        dwh.sales_inventory_fact sif

    LEFT JOIN
        dwh.product_dim pd 
            ON pd.PRODUCT_ID = sif.PRODUCT_ID

    WHERE 
        sif.DDATE = END_DATE
        AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
        AND REGION_CODE = 'REGION_A'
        AND WAREHOUSE_ID = 31

    GROUP BY 
        1
),

/* Продажи по группам */
SALES AS
(
    SELECT 
        PRODUCT_GROUP_NAME,

        ROUND(
            sumIf(
                SALES_AMOUNT,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ), 
            0
        ) AS SALES_AMOUNT_TOTAL,

        ROUND(
            sumIf(
                PROFIT_AMOUNT,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ), 
            0
        ) AS PROFIT_AMOUNT_TOTAL

    FROM 	
        dwh.sales_fact sf

    LEFT JOIN
        dwh.product_dim pd 
            ON pd.PRODUCT_ID = sf.PRODUCT_ID

    WHERE 
        DDATE BETWEEN toDate(END_DATE) - 30 AND END_DATE
        AND WAREHOUSE_ID = 31

    GROUP BY 
        1
)

/* Финальная выборка */
SELECT 
    r.PRODUCT_GROUP_NAME,

    STOCK_VALUE_TOTAL,
    SALES_AMOUNT_TOTAL,
    PROFIT_AMOUNT_TOTAL,

    round(
        (SALES_AMOUNT_TOTAL / SUM(SALES_AMOUNT_TOTAL) OVER()) * 100,
        1
    ) AS SALES_SHARE_PERCENT

FROM
    RESTS r

INNER JOIN
    SALES s 
        ON r.PRODUCT_GROUP_NAME = s.PRODUCT_GROUP_NAME 

WHERE 
    SALES_AMOUNT_TOTAL != 0

GROUP BY 
    1, 2, 3, 4
'''

# Данные для листа 'Нет на остатках'
QUERY_PRODUCTS_WITHOUT_STOCK = '''
-- Выгрузка: позиции без остатков на дату, но с продажами за период
WITH
(
'{end_date}' AS END_DATE
),

/* Остатки на выбранную дату */
RESTS AS
(
    SELECT DISTINCT
        PRODUCT_ID
    FROM
        dwh.sales_inventory_fact sif

    WHERE 
        DDATE = END_DATE
        AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
        AND REGION_CODE = 'REGION_A'
        AND WAREHOUSE_ID = 31

    GROUP BY 
        1
),

/* Список позиций с признаком дефицита */
DEFECT_LIST AS
(
    SELECT 
        PRODUCT_ANALOG_CODE,
        DEFECT_FLAG
    FROM
        dwh.product_defect_registry
    WHERE 
        CREATE_DATE = END_DATE
),

/* Продажи за период */
SALES AS 
(
    SELECT 
        PRODUCT_ID,
        SALES_CHANNEL,

        ROUND(
            sumIf(
                SALES_QTY,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ), 
            0
        ) AS SALES_QTY_TOTAL,

        ROUND(
            sumIf(
                SALES_AMOUNT,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ), 
            0
        ) AS SALES_AMOUNT_TOTAL,

        ROUND(
            sumIf(
                PROFIT_AMOUNT,
                SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
                AND PRODUCT_GROUP_ID IN (6, 29, 32, 13, 12, 11, 72, 70, 26, 14)
            ), 
            0
        ) AS PROFIT_AMOUNT_TOTAL

    FROM 	
        dwh.sales_fact sf

    WHERE 
        DDATE BETWEEN toDate(END_DATE) - 30 AND END_DATE
        AND SALES_CHANNEL IN ('WHOLESALE_REGION_A', 'DISTRIBUTION')
        AND WAREHOUSE_ID IN (31)

    GROUP BY 
        1, 2
)

/* Финальная выборка */
SELECT 
    pd.PRODUCT_ID,
    PRODUCT_NAME,
    MANUFACTURER_NAME,
    DEFECT_FLAG,
    PRODUCT_TOP_FLAG,
    PRIVATE_LABEL_FLAG,

    s.SALES_CHANNEL,
    SALES_QTY_TOTAL,
    SALES_AMOUNT_TOTAL,
    PROFIT_AMOUNT_TOTAL

FROM
    dwh.product_dim pd

LEFT JOIN
    DEFECT_LIST dl 
        ON pd.PRODUCT_ANALOG_CODE = dl.PRODUCT_ANALOG_CODE 

INNER JOIN 
    SALES s 
        ON s.PRODUCT_ID = pd.PRODUCT_ID 

WHERE 
    pd.PRODUCT_ID NOT IN (SELECT PRODUCT_ID FROM RESTS)
    AND SALES_AMOUNT_TOTAL != 0
    AND PRIVATE_LABEL_FLAG NOT IN ('PRIVATE_LABEL')
'''

# Получаем дату прошлой пятницы, от нее в запросе вычисляем данные с ПН по ПТ и с ПТ - 30 дней (для продаж за месяц)
def get_dates():

    today = datetime.today().date()

    # Проверяем понедельник или нет сегодня ИЗМЕНИТЬ ОБРАТНО НА 0 !!!!
    monday = (today.weekday() == 0)

    # Если пн - получаем дату ПТ
    if monday:
        last_friday = today - timedelta(days=3)
        return last_friday
    else:
        return None

# Функция для преобразования данных в колонках датафрейма в числовой тип
def convert_columns_to_numeric_type(
        df: pd.DataFrame,
        columns: list[str]
) -> pd.DataFrame:

    for col in columns:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).astype('float64')

    return df

# Функция для добавления новых РАСЧЕТНЫХ по формулам столбцов в файл.
# Предаем имя столбца, формулу, нужный тип данных (могут быть столбцы в процентах) по желанию цвет заливки заголовка, ширину, номер строки заголовка
def add_column(
        ws,
        name,
        formula,
        format=None,
        fill_color='FFD965',
        width=15,
        header_row=4
):

    # Получаем букву последнего столбца с данными и прибавляем 1, чтобы взять новую букву
    last_col = ws.max_column
    new_column = last_col + 1
    col_letter = get_column_letter(new_column)

    # Устанавливаем ширину столбца
    ws.column_dimensions[col_letter].width = width

    # Заливка цветом, добавление черных границ и центровка с переносом текста
    orange_fill = PatternFill(
        start_color=fill_color,
        end_color=fill_color,
        fill_type="solid"
    )
    thin_border = Border(
         left=Side(style='thin'),
         right=Side(style='thin'),
         top=Side(style='thin'),
         bottom=Side(style='thin')
    )

    alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Заголовок столбца подставляем имя, обозначеаем что это заголовок, шрифт жирный, выравнивание, заливка, границы
    header_cell = ws.cell(row=header_row, column=new_column)
    header_cell.value = name
    header_cell.font = Font(bold=True)
    header_cell.alignment = alignment
    header_cell.fill = orange_fill
    header_cell.border = thin_border

    # Проходимся по каждой ячейке нового столбца и подставляем нужную формулу для вычисления значений и центруем данные
    for row in range(header_row + 1, ws.max_row + 1):

        cell = ws.cell(row=row, column=new_column)

        formatted_formula = formula.format(row=row)
        cell.value = formatted_formula
        cell.alignment = alignment

        if format:
            cell.number_format = format # Если указали формат (текст, цифра, процент) то применяем

"""Редактирование Excel-листа с агрегированными данными по остаткам (Регион A)"""
def edit_general_inventory_excel_region_a(
        file_path,
        report_date=None,
        sheet_name='Summary'
):

    xl_file = load_workbook(file_path)

    # Выбираем нужный лист
    xl_active = xl_file[sheet_name]

    # Стиль заголовка
    header_fill = PatternFill(start_color="B8F782", end_color="B8F782", fill_type="solid")
    for cell in xl_active[1]:
        cell.fill = header_fill
        cell.alignment = Alignment(wrap_text=True)

    # Жирный шрифт + центрирование
    for cell in xl_active[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Вставляем строки сверху
    xl_active.insert_rows(1, amount=3)

    # Колонки с разделителями тысяч
    column_to_separate = [
        'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S',
        'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD'
    ]

    # Ширина колонок
    col_width = {
        'A': 12,
        'B': 12,
        'C': 55,
        'D': 45,
        'E': 35,
        'F': 60
    }

    for col_lett, width in col_width.items():
        xl_active.column_dimensions[col_lett].width = width

    # Период отчета
    start_date = report_date - timedelta(days=30)
    end_date = report_date

    xl_active['A1'] = 'Рабочих дней в периоде'

    xl_active['D1'] = start_date
    xl_active['D1'].font = Font(bold=True)

    xl_active['E1'] = end_date
    xl_active['E1'].font = Font(bold=True)

    xl_active['C1'] = '''=NETWORKDAYS(D1,E1)'''
    xl_active['C1'].fill = PatternFill(start_color="B8F782", end_color="B8F782", fill_type="solid")

    # Δ среднедневных продаж
    add_column(
        xl_active,
        name='Δ ср.дн. продаж',
        formula='''=IFERROR(((AC{row}/5)/(W{row}/$C$1)-1),0)''',
        format='0%',
    )

    # Себестоимость
    add_column(
        xl_active,
        name='Unit Cost',
        formula='''=IFERROR((P{row}/N{row}), 0)''',
        format='0.00'
    )

    # Ценовая категория
    add_column(
        xl_active,
        name='Price Segment',
        formula='''=IF(
                    AI{row}>4000, "4000+",
                        IF(AI{row}>2000,"2000-4000",
                            IF(AI{row}>1000,"1000-2000",
                                IF(AI{row}>500,"500-1000",
                                    IF(AI{row}>300,"300-500",
                                        IF(AI{row}>150,"150-300",   
                                            IF(AI{row}>50,"50-150",
                                                IF(AI{row}>30,"30-50","<30")
                                            )
                                        )
                                    )
                                )
                            )
                        )
                )'''
    )

    # Дни покрытия
    add_column(
        xl_active,
        name='Days Cover',
        formula='=IFERROR((N{row}/(W{row}+V{row})),99999)*C1',
        format='0'
    )

    # Категория запаса
    add_column(
        xl_active,
        name='Stock Bucket',
        formula='''=IF(
                    P{row}>0,
                    IF(
                        AK{row}>99998,"7. no sales",
                        (IF(
                            AK{row}>360,"6. 360+",
                            IF(
                                AK{row}>180,"5. 180-360",
                                IF(
                                    AK{row}>60,"4. 60-180",
                                    IF(
                                        AK{row}>30,"3. 30-60",
                                        IF(
                                            AK{row}>14,"2. 14-30",
                                            IF(
                                                AK{row}>8,"1. 7-14",
                                                IF(
                                                    AK{row}>0,"0. 0-7",
                                                    "8. no stock"
                                                )
                                            )
                                        )
                                    )
                                )
                            )
                        )
                    )
                    ),"8. no stock")''',
        width=15,
        format='@',
    )

    # Автофильтр
    full_range = "A4:" + get_column_letter(xl_active.max_column) + str(xl_active.max_row)
    xl_active.auto_filter.ref = full_range

    # Формат тысяч
    for row in xl_active.iter_rows(min_row=4, max_col=xl_active.max_column - 1, max_row=xl_active.max_row):
        for cell in row:
            if cell.column_letter in column_to_separate and isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'

    xl_file.save(file_path)


"""Редактирование Excel-листа с агрегированными данными по остаткам (Регион B)"""
def edit_general_inventory_excel_region_b(
        file_path,
        report_date=None,
        sheet_name='Summary'
):

    xl_file = load_workbook(file_path)
    xl_active = xl_file[sheet_name]

    header_fill = PatternFill(start_color="B8F782", end_color="B8F782", fill_type="solid")
    for cell in xl_active[1]:
        cell.fill = header_fill
        cell.alignment = Alignment(wrap_text=True)

    for cell in xl_active[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    xl_active.insert_rows(1, amount=3)

    column_to_separate = [
        'A', 'B', 'K', 'L', 'P', 'Q', 'R', 'S',
        'T', 'U', 'V', 'W', 'X', 'Y'
    ]

    col_width = {
        'A': 12,
        'B': 12,
        'C': 45,
        'D': 40,
        'E': 30,
        'F': 18,
        'G': 30,
        'H': 30,
        'I': 30,
        'J': 45,
    }

    for col_lett, width in col_width.items():
        xl_active.column_dimensions[col_lett].width = width

    start_date = report_date - timedelta(days=30)
    end_date = report_date

    xl_active['A1'] = 'Рабочих дней в периоде'

    xl_active['D1'] = start_date
    xl_active['D1'].font = Font(bold=True)

    xl_active['E1'] = end_date
    xl_active['E1'].font = Font(bold=True)

    xl_active['C1'] = '''=NETWORKDAYS(D1,E1)'''
    xl_active['C1'].fill = PatternFill(start_color="B8F782", end_color="B8F782", fill_type="solid")

    # Дни покрытия
    add_column(
        xl_active,
        name='Days Cover',
        formula='=IFERROR((P{row}/(W{row}/C1)),99999)',
        format='0'
    )

    # Дни покрытия с учетом канала
    add_column(
        xl_active,
        name='Days Cover (Adj)',
        formula='=IFERROR((K{row}/((V{row}+W{row})/C1)),99999)',
        format='0'
    )

    # Категория запаса
    add_column(
        xl_active,
        name='Stock Bucket',
        formula='''=IF(
                    AC{row}>99998, "7. no sales",
                    IF(
                        AC{row}>360,"6.360+",
                        IF(
                            AC{row}>180,"5.180-360",
                            IF(
                                AC{row}>60,"4.60-180",
                                IF(
                                    AC{row}>30,"3.30-60",
                                    IF(
                                        AC{row}>14,"2.14-30",
                                        IF(
                                            AC{row}>8,"1.7-14",
                                            IF(
                                                AC{row}>0,"0.0-7","8. no stock"
                                            )
                                        )
                                    )
                                )
                            )
                        )
                    )
                )''',
        format='0.0'
    )

    full_range = "A4:" + get_column_letter(xl_active.max_column) + str(xl_active.max_row)
    xl_active.auto_filter.ref = full_range

    for row in xl_active.iter_rows(min_row=4, max_col=xl_active.max_column - 1, max_row=xl_active.max_row):
        for cell in row:
            if cell.column_letter in column_to_separate and isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'

    xl_file.save(file_path)

"""Редактируем лист Excel с агрегированными данными по товарным группам"""
def edit_excel_inventory_by_groups(
        file_path,
        report_date=None,
        sheet_name='По группам'
):

    # Столбцы для суммирования в строке ИТОГО
    columns_to_sum = ['B', 'C', 'D']

    # Ширина столбцов
    col_width = {
        'A': 65,
        'B': 20,
        'C': 17,
        'D': 15,
        'E': 15,
    }

    xl_file = load_workbook(file_path)
    xl_active = xl_file[sheet_name]

    # Стиль заголовка
    header_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    for cell in xl_active[1]:
        cell.fill = header_fill
        cell.alignment = Alignment(vertical='center', horizontal='center', wrap_text=True)

    # Вставляем строки сверху
    xl_active.insert_rows(1, amount=3)

    # Ширина столбцов
    for col_lett, width in col_width.items():
        xl_active.column_dimensions[col_lett].width = width

    # Автофильтр
    full_range = "A4:" + get_column_letter(xl_active.max_column) + str(xl_active.max_row)
    xl_active.auto_filter.ref = full_range

    # Строка ИТОГО
    last_data_row = xl_active.max_row + 1

    xl_active[f'A{last_data_row}'] = 'Итого'
    xl_active[f'A{last_data_row}'].font = Font(size=14, bold=True)

    for col_letter in columns_to_sum:
        formula = f'=SUM({col_letter}4:{col_letter}{last_data_row - 1})'
        xl_active[f'{col_letter}{last_data_row}'] = formula
        xl_active[f'{col_letter}{last_data_row}'].font = Font(size=12, bold=True)
        xl_active[f'{col_letter}{last_data_row}'].number_format = '#,##0'

    # Формат тысяч
    for row in xl_active.iter_rows(min_row=4, max_col=xl_active.max_column - 1, max_row=xl_active.max_row):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'

    xl_file.save(file_path)


"""Редактируем лист Excel с агрегированными данными по категориальным признакам"""
def edit_excel_inventory_by_categories(
        file_path,
        report_date=None,
        sheet_name='Остатки по категориям'
):

    columns_to_sum = ['B']

    col_width = {
        'A': 50,
        'B': 30,
    }

    xl_file = load_workbook(file_path)
    xl_active = xl_file[sheet_name]

    header_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    for cell in xl_active[1]:
        cell.fill = header_fill
        cell.alignment = Alignment(vertical='center', horizontal='center', wrap_text=True)

    for col_lett, width in col_width.items():
        xl_active.column_dimensions[col_lett].width = width

    full_range = "A1:" + get_column_letter(xl_active.max_column) + str(xl_active.max_row)
    xl_active.auto_filter.ref = full_range

    # Строка ИТОГО
    last_data_row = xl_active.max_row + 1

    xl_active[f'A{last_data_row}'] = 'Итого'
    xl_active[f'A{last_data_row}'].font = Font(size=14, bold=True)
    xl_active[f'A{last_data_row}'].fill = header_fill

    for col_letter in columns_to_sum:
        formula = f'=SUM({col_letter}2:{col_letter}{last_data_row - 1})'
        xl_active[f'{col_letter}{last_data_row}'] = formula
        xl_active[f'{col_letter}{last_data_row}'].font = Font(size=12, bold=True)
        xl_active[f'{col_letter}{last_data_row}'].fill = header_fill
        xl_active[f'{col_letter}{last_data_row}'].number_format = '#,##0'

    # Формат тысяч
    for row in xl_active.iter_rows(min_row=2, max_col=xl_active.max_column, max_row=xl_active.max_row):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'

    xl_file.save(file_path)


"""Редактируем лист Excel с аналитикой продаж и остатков по группам"""
def edit_excel_inventory_sales_groups(
        file_path,
        report_date=None,
        sheet_name='Аналитика по группам'
):

    columns_to_sum = ['B','C','D','E','F','G','H','I','J','K']

    col_width = {
        'A': 65,
        'B': 30,
        'C': 15,
        'D': 15,
        'E': 15,
        'F': 20,
        'G': 20,
        'H': 20,
        'I': 15,
    }

    xl_file = load_workbook(file_path)
    xl_active = xl_file[sheet_name]

    header_fill = PatternFill(start_color="B8F782", end_color="B8F782", fill_type="solid")

    for cell in xl_active[1]:
        cell.fill = header_fill
        cell.alignment = Alignment(vertical='center', horizontal='center', wrap_text=True)

    xl_active.insert_rows(1, amount=3)

    # Подписи периодов
    xl_active['A1'] = 'Период: начало месяца — отчетная дата'
    xl_active['A2'] = 'Период: полный текущий месяц'

    today = datetime.now()

    if today.day in (1, 2, 3):
        if today.month == 1:
            start_of_period = today.replace(year=today.year - 1, month=12, day=1)
        else:
            start_of_period = today.replace(month=today.month - 1, day=1)
    else:
        start_of_period = today.replace(day=1)

    xl_active['B1'] = start_of_period.strftime('%d.%m.%Y')
    xl_active['C1'] = report_date.strftime('%d.%m.%Y')

    start_of_month = today.replace(day=1)
    xl_active['B2'] = start_of_month.strftime('%d.%m.%Y')

    if start_of_month.month == 12:
        end_of_month = start_of_month.replace(year=start_of_month.year + 1, month=1, day=1) - timedelta(days=1)
    else:
        end_of_month = start_of_month.replace(month=start_of_month.month + 1, day=1) - timedelta(days=1)

    xl_active['C2'] = end_of_month.strftime('%d.%m.%Y')

    # Рабочие дни
    xl_active['D1'] = '''=NETWORKDAYS(B1,C1)'''
    xl_active['D1'].fill = header_fill

    xl_active['D2'] = '''=NETWORKDAYS(B2,C2)'''
    xl_active['D2'].fill = header_fill

    # Прогноз продаж
    add_column(
        xl_active,
        name='Forecast Revenue',
        formula='''=G{row}/D1*D2''',
        format='0'
    )

    # Прогноз прибыли
    add_column(
        xl_active,
        name='Forecast Profit',
        formula='''=I{row}/D1*D2''',
        format='0'
    )

    # Δ к прошлому месяцу
    add_column(
        xl_active,
        name='% vs Prev Month Revenue',
        formula='''=IFERROR((J{row}/F{row}-1),0)''',
        format='0.0%'
    )

    add_column(
        xl_active,
        name='% vs Prev Month Profit',
        formula='''=IFERROR((K{row}/H{row}-1),0)''',
        format='0.0%'
    )

    # Автофильтр
    full_range = "A4:" + get_column_letter(xl_active.max_column) + str(xl_active.max_row)
    xl_active.auto_filter.ref = full_range

    # ИТОГО
    last_data_row = xl_active.max_row + 1

    xl_active[f'A{last_data_row}'] = 'Итого'
    xl_active[f'A{last_data_row}'].font = Font(size=14, bold=True)
    xl_active[f'A{last_data_row}'].fill = header_fill

    for col_letter in columns_to_sum:
        formula = f'=SUM({col_letter}5:{col_letter}{last_data_row - 1})'
        xl_active[f'{col_letter}{last_data_row}'] = formula
        xl_active[f'{col_letter}{last_data_row}'].font = Font(size=12, bold=True)
        xl_active[f'{col_letter}{last_data_row}'].number_format = '#,##0'

    # Формат + границы
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    for row in xl_active.iter_rows(min_row=4):
        for cell in row:
            if cell.column_letter in columns_to_sum:
                cell.number_format = '#,##0'
            cell.border = thin_border

    xl_file.save(file_path)

"""Редактирование Excel-листа: позиции без остатков (Region A)"""
def edit_excel_not_on_inventory_region_a(
        file_path,
        report_date=None,
        sheet_name='Нет на остатках'
):

    col_width = {
        'A': 10,
        'B': 65,
        'C': 40,
        'D': 15,
        'E': 15,
        'F': 20,
        'G': 30,
        'H': 15,
        'I': 15,
        'J': 15
    }

    columns_to_center = ['D','E','F','H','I','J']
    columns_to_separate = ['H','I','J']

    xl_file = load_workbook(file_path)
    xl_active = xl_file[sheet_name]

    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    header_fill = PatternFill(start_color="B8F782", end_color="B8F782", fill_type="solid")

    for cell in xl_active[1]:
        cell.fill = header_fill
        cell.alignment = Alignment(vertical='center', horizontal='center', wrap_text=True)

    xl_active.insert_rows(1, amount=1)

    for col_lett, width in col_width.items():
        xl_active.column_dimensions[col_lett].width = width

    for col_letter in columns_to_center:
        for cell in xl_active[col_letter][1:]:
            cell.alignment = center_alignment

    full_range = "A2:" + get_column_letter(xl_active.max_column) + str(xl_active.max_row)
    xl_active.auto_filter.ref = full_range

    for row in xl_active.iter_rows(min_row=2, max_col=xl_active.max_column, max_row=xl_active.max_row):
        for cell in row:
            if cell.column_letter in columns_to_separate and isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'

    xl_file.save(file_path)


# ================================
# EXECUTE QUERY → DATAFRAME BLOCK
# ================================

def execute_query_general_region_b(report_date: str) -> pd.DataFrame:
    """Получение агрегированных данных по остаткам, продажам и признакам (Region B)"""

    column_names = [
        "Код позиции",
        "Аналог-код",
        "Наименование",
        "Производитель",
        "Бренд",
        "Ценовой сегмент",
        "Товарная группа",
        "Категория",
        "Подкатегория",
        "Бизнес-группа",
        "Остатки, шт.",
        "Остатки, руб.",
        "Ассортиментный признак",
        "Дефицит",
        "Private Label",
        "Остатки (ключевой ассортимент), шт.",
        "Остатки (ключевой ассортимент), руб.",
        "Остатки (категория M), шт.",
        "Остатки (категория M), руб.",
        "Max дней хранения",
        "Min дней хранения",
        "Продажи Retail, шт.",
        "Продажи Wholesale, шт.",
        "Выручка Wholesale, руб.",
        "Прибыль Wholesale, руб.",
        "ABC qty",
        "ABC revenue",
        "ABC profit"
    ]

    numeric_cols = [
        "Остатки, шт.",
        "Остатки, руб.",
        "Остатки (ключевой ассортимент), шт.",
        "Остатки (ключевой ассортимент), руб.",
        "Остатки (категория M), шт.",
        "Остатки (категория M), руб.",
        "Max дней хранения",
        "Min дней хранения",
        "Продажи Retail, шт.",
        "Продажи Wholesale, шт.",
        "Выручка Wholesale, руб.",
        "Прибыль Wholesale, руб.",
    ]

    query = QUERY_REPORT_UFO_RESTS_GENERAL.format(end_date=report_date)
    result = client.execute(query)

    df = pd.DataFrame(result, columns=column_names)

    convert_columns_to_numeric_type(df, numeric_cols)

    return df


def execute_query_general_region_a(report_date: str) -> pd.DataFrame:
    """Получение агрегированных данных по остаткам и продажам (Region A)"""

    column_names = [
        "Код позиции",
        "Аналог-код",
        "Наименование",
        "Производитель",
        "Бренд",
        "ТОП ассортимент",
        "Private Label",
        "Ассортиментный признак",
        "Буфер",
        "Остатки всего, шт.",
        "Резерв, шт.",
        "Остатки всего, руб.",
        "Остатки ключевые, шт.",
        "Резерв ключевые, шт.",
        "Остатки ключевые, руб.",
        "Остатки D",
        "Остатки X",
        "Остатки M",
        "Max дней",
        "Min дней",
        "Продажи Retail",
        "Продажи Wholesale",
        "Выручка Wholesale",
        "Прибыль Wholesale",
        "Продажи Distribution",
        "Выручка Distribution",
        "Прибыль Distribution",
        "Продажи 5 дней",
        "Выручка 5 дней",
        "ABC qty",
        "ABC revenue",
        "ABC profit"
    ]

    numeric_cols = column_names[9:29]

    query = QUERY_REPORT_CFO_RESTS_GENERAL.format(end_date=report_date)
    result = client.execute(query)

    df = pd.DataFrame(result, columns=column_names)

    convert_columns_to_numeric_type(df, numeric_cols)

    df = df.sort_values(
        by="Остатки всего, руб.",
        ascending=False
    )

    return df


def execute_inventory_by_category_region_b(report_date: str) -> pd.DataFrame:
    """Агрегация остатков по категориальным признакам"""

    column_names = [
        "Категория",
        "Остатки, руб."
    ]

    numeric_cols = ["Остатки, руб."]

    query = QUERY_RESTS_OF_LETTERS.format(end_date=report_date)
    result = client.execute(query)

    df = pd.DataFrame(result, columns=column_names)

    convert_columns_to_numeric_type(df, numeric_cols)

    return df


def execute_inventory_sales_groups_region_b(report_date: str) -> pd.DataFrame:
    """Агрегация продаж и остатков по бизнес-группам"""

    column_names = [
        "Бизнес-группа",
        "Остатки на начало мес., руб.",
        "SKU на начало",
        "Остатки текущие, руб.",
        "SKU текущие",
        "Выручка прошлый месяц",
        "Выручка текущий месяц",
        "Прибыль прошлый месяц",
        "Прибыль текущий месяц",
    ]

    numeric_cols = column_names[1:]

    query = QUERY_RESTS_SALES_CO_GROUPS_UFO.format(end_date=report_date)
    result = client.execute(query)

    df = pd.DataFrame(result, columns=column_names)

    convert_columns_to_numeric_type(df, numeric_cols)

    return df


def execute_inventory_by_groups_region_a(report_date: str) -> pd.DataFrame:
    """Остатки и продажи по товарным группам"""

    column_names = [
        "Товарная группа",
        "Остатки, руб.",
        "Выручка, руб.",
        "Прибыль, руб.",
        "% доля"
    ]

    numeric_cols = column_names[1:]

    query = QUERY_RESTS_SALES_KP_OF_GROUPS.format(end_date=report_date)
    result = client.execute(query)

    df = pd.DataFrame(result, columns=column_names)

    convert_columns_to_numeric_type(df, numeric_cols)

    df = df.sort_values(
        by="Выручка, руб.",
        ascending=False
    )

    return df

def execute_data_not_on_inventory(
        report_date: str
) -> pd.DataFrame:
    """Преобразование данных по позициям без остатков → DataFrame"""

    column_names = [
        "Код позиции",
        "Наименование",
        "Производитель",
        "Признак дефицита",
        "ТОП ассортимент",
        "Private Label",
        "Канал продаж",
        "Продажи, шт.",
        "Выручка, руб.",
        "Прибыль, руб."
    ]

    numeric_cols = [
        "Продажи, шт.",
        "Выручка, руб.",
        "Прибыль, руб."
    ]

    query = QUERY_NOT_ON_RESTS.format(end_date=report_date)
    result = client.execute(query)

    df = pd.DataFrame(result, columns=column_names)

    convert_columns_to_numeric_type(df, numeric_cols)

    df = df.sort_values(
        by="Выручка, руб.",
        ascending=False
    )

    return df


# =========================
# EXPORT → EXCEL (Region A)
# =========================

def export_to_excel_region_a(
        data,
        output_dir,
        report_date=None
):
    """Экспорт Excel-отчета (Region A)"""

    filename = f'inventory_report_region_a_{report_date}.xlsx'
    filepath = os.path.join(output_dir, filename)

    df_general = pd.DataFrame(data)
    df_groups = execute_inventory_by_groups_region_a(report_date)
    df_not_on_stock = execute_data_not_on_inventory(report_date)

    with pd.ExcelWriter(filepath, engine='openpyxl') as writer:

        if not df_general.empty:
            df_general.to_excel(writer, sheet_name='Summary', index=False)

        if not df_groups.empty:
            df_groups.to_excel(writer, sheet_name='By Groups', index=False)

        if not df_not_on_stock.empty:
            df_not_on_stock.to_excel(writer, sheet_name='No Stock', index=False)

    # Formatting
    edit_general_inventory_excel_region_a(
        file_path=filepath,
        report_date=report_date,
        sheet_name='Summary'
    )

    edit_excel_inventory_by_groups(
        file_path=filepath,
        report_date=report_date,
        sheet_name='By Groups'
    )

    edit_excel_not_on_inventory_region_a(
        file_path=filepath,
        report_date=report_date,
        sheet_name='No Stock'
    )


# =========================
# EXPORT → EXCEL (Region B)
# =========================

def export_to_excel_region_b(data, output_dir, report_date=None):
    """Экспорт Excel-отчета (Region B)"""

    filename = f'inventory_report_region_b_{report_date}.xlsx'
    filepath = os.path.join(output_dir, filename)

    df_general = pd.DataFrame(data)
    df_categories = execute_inventory_by_category_region_b(report_date)
    df_groups = execute_inventory_sales_groups_region_b(report_date)

    with pd.ExcelWriter(filepath, engine='openpyxl') as writer:

        if not df_general.empty:
            df_general.to_excel(writer, sheet_name='Summary', index=False)

        if not df_categories.empty:
            df_categories.to_excel(writer, sheet_name='By Category', index=False)

        if not df_groups.empty:
            df_groups.to_excel(writer, sheet_name='Sales & Inventory', index=False)

    # Formatting
    edit_general_inventory_excel_region_b(
        file_path=filepath,
        report_date=report_date,
        sheet_name='Summary'
    )

    edit_excel_inventory_by_categories(
        file_path=filepath,
        report_date=report_date,
        sheet_name='By Category'
    )

    edit_excel_inventory_sales_groups(
        file_path=filepath,
        report_date=report_date,
        sheet_name='Sales & Inventory'
    )


# =========================
# MAIN PIPELINE
# =========================

def main(
        dir_region_a,
        dir_region_b
):

    report_date = get_dates()

    if report_date:

        df_region_a = execute_query_general_region_a(report_date)
        export_to_excel_region_a(df_region_a, dir_region_a, report_date)

        df_region_b = execute_query_general_region_b(report_date)
        export_to_excel_region_b(df_region_b, dir_region_b, report_date)


# =========================
# LOCAL RUN / AIRFLOW DAG
# =========================

if os.name == 'nt':

    # Локальные директории
    file_directory_region_a = r'C:\Reports\Inventory\Region_A'
    file_directory_region_b = r'C:\Reports\Inventory\Region_B'

    main(file_directory_region_a, file_directory_region_b)

else:
    from airflow import DAG
    from airflow.providers.standard.operators.python import PythonOperator

    with DAG(
            dag_id='inventory_reporting_excel_pipeline',
            schedule_interval='17 7 * * *',
            start_date=datetime(2025, 6, 1),
            tags=['inventory', 'reporting', 'excel'],
            catchup=False,

            access_control=dict(
                analytics_role={'can_read', 'can_edit'}
            ),

            default_args=dict(
                owner='data_team',
                email='data-team@company.com',
                email_on_failure=True,
                depends_on_past=False,
                retries=3,
                retry_delay=timedelta(minutes=5),
            ),
    ) as dag:

        run_main_pipeline = PythonOperator(
            task_id='generate_inventory_excel_reports',
            python_callable=main,
            op_kwargs=dict(
                dir_region_a='/opt/airflow/reports/region_a',
                dir_region_b='/opt/airflow/reports/region_b'
            ),
        )

        run_main_pipeline
