import os
import re
import datetime

import numpy as np
import pandas as pd
from clickhouse_driver import Client


INSERT_PLAN_FACT_BY_CONCERN = '''
INSERT INTO dwh_prod.kpi_directors_plan_fact_by_manufacturers (
    DDATE,
    POST,
    DISTRICT,
    CONCERNS,
    CONCERN_NAME,
    PLAN_TYPE,
    PLAN,
    FACT,
    FACT_INCREASE,
    IS_COMPLETE,
    COLOR,
    AVG_DAYS_RESTS,
    SUM_REST_LAST_DATE,
    COUNT_DAYS_IN_MONTH,
    TURNOVER_TZ
)

WITH

PLAN AS (
    SELECT
        arrayJoin(arrayMap(
            x -> toStartOfMonth(toDate(x)),
            range(
                toUInt32(toDate(RAW_DATA.DDATE)),
                toUInt32(toDate(RAW_DATA.DDATE) + INTERVAL 3 MONTH),
                31
            )
        )) AS DDATE,

        RAW_DATA.POST AS POST,
        RAW_DATA.CONCERNS AS CONCERNS,

        /* Manufacturer name enrichment */
        ifNull(
            REF.CONCERN_NAME,
            RAW_DATA.CONCERN_NAME
        ) AS CONCERN_NAME,

        RAW_DATA.PLAN AS PLAN,
        RAW_DATA.PLAN_TYPE AS PLAN_TYPE

    FROM dwh_prod.kpi_plan_fact_raw RAW_DATA

    LEFT ANY JOIN (
        SELECT DISTINCT
            CONCERNS,
            CONCERN_NAME
        FROM dwh_prod.product_reference_view
    ) REF
        ON REF.CONCERNS = RAW_DATA.CONCERNS
),

ALLOW_PRODUCTS AS (
    SELECT
        MEDS,
        CONCERNS,
        MAIN_CONCERN_NAME
    FROM dwh_prod.product_dictionary
    WHERE CONCERNS IN (
        SELECT CONCERNS FROM PLAN
    )
),

FACT AS (
    SELECT
        toNullable(toStartOfMonth(SALES.DDATE)) AS DDATE,

        toNullable(
            multiIf(
                SALES.SALES_SUBSPECIES IN (
                    'channel_region_a',
                    'channel_distributors'
                ),
                'Commercial Director Region A',

                SALES.SALES_SUBSPECIES = 'channel_region_b',
                'Commercial Director Region B',

                'Invalid Value'
            )
        ) AS POST,

        toNullable(ALLOW_PRODUCTS.CONCERNS) AS CONCERNS,
        toNullable(ALLOW_PRODUCTS.MAIN_CONCERN_NAME) AS CONCERN_NAME,

        toInt32(
            ROUND(SUM(SALES.SUM_COST_NONDS))
        ) AS FACT

    FROM dwh_prod.sales_transactions SALES

    INNER JOIN ALLOW_PRODUCTS
        ON ALLOW_PRODUCTS.MEDS = SALES.MEDS

    WHERE
        toYear(SALES.DDATE) >= 2024
        AND SALES.DDATE <= today()
        AND POST <> 'Invalid Value'

        AND SALES.STORAGE IN (31, 36, 39)

        /* Remove virtual entities */
        AND SALES.CUSTOMERS NOT IN (
            576190, 585895, 651677
        )

        AND SALES.DSIGN1 IN (
            10101, 10109, 10111, 10113
        )

        AND (DDATE, ALLOW_PRODUCTS.CONCERNS, POST) IN (
            SELECT DDATE, CONCERNS, POST
            FROM PLAN
        )

    GROUP BY
        DDATE,
        POST,
        CONCERNS,
        CONCERN_NAME
),

/* STOCK BALANCES */

RESTS_AVG_AND_MAX_DAY AS
(
    WITH

    MAX_DATE_MONTH AS (
        SELECT
            toStartOfMonth(DDATE) AS MONTH_START,
            CONCERNS,
            MAX(DDATE) AS MAX_DATE
        FROM dwh_prod.stock_balances rt
        LEFT JOIN dwh_prod.product_dictionary bm
            ON bm.MEDS = rt.MEDS
        WHERE
            DDATE >= '2023-01-01'
            AND STORAGE IN (31,36,39)
            AND GOODS_GROUPS NOT IN (7,27,25)
        GROUP BY 1,2
    ),

    RESTS_MAX_DATE_MONTH AS (
        SELECT
            mdm.MONTH_START,
            bm.CONCERNS,
            ROUND(
                SUM(rt.SUM_REST_NONDS_NOKSP),0
            ) AS SUM_REST_LAST_DATE,

            multiIf(
                STORAGE = 31, 'Region A',
                STORAGE IN (36,39), 'Region B',
                'Other'
            ) AS DISTRICT

        FROM dwh_prod.stock_balances rt
        LEFT JOIN dwh_prod.product_dictionary bm
            ON bm.MEDS = rt.MEDS

        INNER JOIN MAX_DATE_MONTH mdm
            ON toStartOfMonth(rt.DDATE) = mdm.MONTH_START
            AND bm.CONCERNS = mdm.CONCERNS
            AND rt.DDATE = mdm.MAX_DATE

        WHERE rt.STORAGE IN (31,36,39)

        GROUP BY 1,2,4
    ),

    RESTS_MAX_DATE_TOTAL AS (
        SELECT
            MONTH_START,
            CONCERNS,
            SUM_REST_LAST_DATE,
            DISTRICT
        FROM RESTS_MAX_DATE_MONTH

        UNION ALL

        SELECT
            MONTH_START,
            CONCERNS,
            SUM(SUM_REST_LAST_DATE),
            district_variant
        FROM RESTS_MAX_DATE_MONTH
        ARRAY JOIN ['Total','Other'] AS district_variant
        GROUP BY MONTH_START, CONCERNS, district_variant
    ),

    RESTS_GENERAL AS (
        SELECT
            m.CONCERNS,
            brt.STORAGE,
            DDATE,
            GOODS_GROUPS,
            SUM(SUM_REST_NONDS_NOKSP)
                AS SUM_REST_NONDS_NOKSP
        FROM dwh_prod.stock_balances brt
        LEFT JOIN dwh_prod.product_dictionary m
            ON m.MEDS = brt.MEDS
        WHERE
            DDATE >= '2023-01-01'
            AND STORAGE IN (31,36,39)
            AND GOODS_GROUPS NOT IN (7,27,25)
        GROUP BY
            CONCERNS,
            STORAGE,
            DDATE,
            GOODS_GROUPS
    ),

    AVG_MONTH_RESTS_PRICES AS (
        SELECT
            CONCERNS,
            toStartOfMonth(DDATE) AS MONTH_START,

            ROUND(
                sum(SUM_REST_NONDS_NOKSP)
                / COUNT(DISTINCT DDATE)
            ,0) AS AVG_COSTS,

            multiIf(
                STORAGE = 31,'Region A',
                STORAGE IN (36,39),'Region B',
                'Other'
            ) AS DISTRICT

        FROM RESTS_GENERAL
        GROUP BY 1,2,DISTRICT

        UNION ALL

        SELECT
            CONCERNS,
            toStartOfMonth(DDATE),
            ROUND(
                sum(SUM_REST_NONDS_NOKSP)
                / COUNT(DISTINCT DDATE)
            ,0),
            district_variant
        FROM RESTS_GENERAL
        ARRAY JOIN ['Total','Other'] AS district_variant
        WHERE STORAGE IN (31,36,39)
        GROUP BY 1,2,4
    )

    SELECT
        amr.MONTH_START,
        amr.CONCERNS,
        amr.DISTRICT,
        amr.AVG_COSTS,
        rmt.SUM_REST_LAST_DATE

    FROM AVG_MONTH_RESTS_PRICES amr

    LEFT JOIN RESTS_MAX_DATE_TOTAL rmt
        ON amr.MONTH_START = rmt.MONTH_START
        AND amr.CONCERNS = rmt.CONCERNS
        AND amr.DISTRICT = rmt.DISTRICT
)

SELECT
    DDATE,
    POST,
    DISTRICT,
    CONCERNS,
    CONCERN_NAME,
    PLAN_TYPE,
    PLAN,
    FACT,

    SUM(FACT) OVER (
        PARTITION BY
            POST,
            CONCERNS,
            toStartOfQuarter(DDATE)
        ORDER BY DDATE
        ROWS BETWEEN
            UNBOUNDED PRECEDING
            AND CURRENT ROW
    ) AS FACT_INCREASE,

    FACT_INCREASE > PLAN AS IS_COMPLETE,

    multiIf(
        IS_COMPLETE AND PLAN_TYPE = 0,'Dark Green',
        NOT IS_COMPLETE AND PLAN_TYPE = 0,'Dark Red',
        IS_COMPLETE AND PLAN_TYPE = 1,'Light Green',
        NOT IS_COMPLETE AND PLAN_TYPE = 1,'Light Red',
        'Other'
    ) AS COLOR,

    raamd.AVG_COSTS AS AVG_DAYS_RESTS,
    raamd.SUM_REST_LAST_DATE,

    toDayOfMonth(
        toLastDayOfMonth(DDATE)
    ) AS COUNT_DAYS_IN_MONTH,

    ROUND(
        IF(
            DDATE <= toStartOfMonth(today()),
            (AVG_DAYS_RESTS / FACT)
            * COUNT_DAYS_IN_MONTH,
            0
        ),0
    ) AS TURNOVER_TZ

FROM (
    SELECT
        PLAN.DDATE,
        PLAN.POST,

        multiIf(
            POST ILIKE '%Region A%',
            'Region A',
            POST ILIKE '%Region B%',
            'Region B',
            'Total'
        ) AS DISTRICT,

        PLAN.CONCERNS,
        PLAN.CONCERN_NAME,
        PLAN.PLAN_TYPE,
        PLAN.PLAN,
        FACT.FACT

    FROM PLAN

    LEFT JOIN FACT
        ON FACT.DDATE = PLAN.DDATE
        AND FACT.POST = PLAN.POST
        AND FACT.CONCERNS = PLAN.CONCERNS

    UNION ALL

    SELECT
        PLAN.DDATE,
        'Procurement Director',
        'Total',
        PLAN.CONCERNS,
        PLAN.CONCERN_NAME,
        PLAN.PLAN_TYPE,
        SUM(PLAN.PLAN),
        SUM(FACT.FACT)

    FROM PLAN
    LEFT JOIN FACT
        ON FACT.DDATE = PLAN.DDATE
        AND FACT.POST = PLAN.POST
        AND FACT.CONCERNS = PLAN.CONCERNS

    GROUP BY
        DDATE,
        CONCERNS,
        CONCERN_NAME,
        PLAN_TYPE

    UNION ALL

    SELECT
        PLAN.DDATE,
        'Marketing Director',
        'Other',
        PLAN.CONCERNS,
        PLAN.CONCERN_NAME,
        PLAN.PLAN_TYPE,
        SUM(PLAN.PLAN),
        SUM(FACT.FACT)

    FROM PLAN
    LEFT JOIN FACT
        ON FACT.DDATE = PLAN.DDATE
        AND FACT.POST = PLAN.POST
        AND FACT.CONCERNS = PLAN.CONCERNS

    GROUP BY
        DDATE,
        CONCERNS,
        CONCERN_NAME,
        PLAN_TYPE
) AWD

LEFT JOIN RESTS_AVG_AND_MAX_DAY raamd
    ON AWD.DDATE = raamd.MONTH_START
    AND raamd.CONCERNS = AWD.CONCERNS
    AND AWD.DISTRICT = raamd.DISTRICT

ORDER BY
    POST,
    CONCERNS,
    DDATE,
    AVG_DAYS_RESTS,
    SUM_REST_LAST_DATE
'''

INSERT_MARKETING_TABLE = '''
INSERT INTO dwh_prod.kpi_marketing_plan_fact
-- МАРКЕТИНГ

WITH

/* 
   Берем управленческий отчет (план + факт)
   Используется единый источник финансовой отчетности
*/
cte_report AS 
(
    SELECT 
        *
    FROM finance_mart.management_report AS rep
    LEFT JOIN finance_mart.management_structure AS org
        ON rep.ID_CFO = org.ID_CFO
    WHERE
        CFO_level1 = 'Оптовое бизнес-направление'
        AND `DATE` >= '2024-01-01'
),

/*
   ПЛАН маркетинга.
   Используется «старый» контур планирования
   (включает кредит-ноты).
*/
MARKETING_OLD_PLAN AS
(
    SELECT 
        `DATE` AS DDATE,
        ifNull(sum(PLAN), 0) AS PLAN

    FROM cte_report cr

    LEFT JOIN dwh_prod.channel_dictionary ch
        ON ch.GUID_UNIT = cr.ExtTradePoint_GUID

    WHERE 
        YEAR(DDATE) >= '2024'
        AND ID_SCENARIOS_NAME = 'PLAN'
        AND ID_REPORTS = '829f471a-a4bc-11ee-8167-fc0f7d8d78c5'
        AND ID_ELEMENTS IN (
            '829f47a3-a4bc-11ee-8167-fc0f7d8d78c5'  -- Маркетинговый доход
        )
        AND SALES_SUBSPECIES IN (
            'channel_distributors',
            'channel_region_a',
            'channel_region_b'
        )

    GROUP BY DDATE
),

/*
   Новый факт маркетинга.
   Используется только для исторических периодов,
   но не применяется в KPI-расчете 2025.
*/
MARKETING_NEW_FACT AS 
(
    SELECT 
        `DATE` AS DDATE,
        ifNull(sum(FACT), 0) AS FACT

    FROM cte_report cr

    LEFT JOIN dwh_prod.channel_dictionary ch
        ON ch.GUID_UNIT = cr.ExtTradePoint_GUID

    WHERE 
        YEAR(DDATE) >= '2024'
        AND ID_SCENARIOS_NAME = 'FACT'
        AND ID_REPORTS = '829f471a-a4bc-11ee-8167-fc0f7d8d78c5'
        AND ID_ELEMENTS IN (
            '829f47a3-a4bc-11ee-8167-fc0f7d8d78c5'
        )
        AND SALES_SUBSPECIES IN (
            'channel_distributors',
            'channel_region_a',
            'channel_region_b'
        )

    GROUP BY DDATE
),

/*
   Факт маркетинга «старого контура» за 2025.
   Используется для корректного KPI,
   т.к. в новом контуре учитываются кредит-ноты.
*/
MARKETING_OLD_FACT_2025 AS 
(
    SELECT 
        DDATE,
        ROUND(SUM(FACT), 0) AS FACT_MARKETING_OLD
    FROM dwh_prod.marketing_legacy_fact_2025
    GROUP BY 1
)

-----------------------------------------------------

SELECT
    p.DDATE,

    ROUND(PLAN, 0) AS PLAN,
    ROUND(PLAN / 1000000, 1) AS PLAN_MLN,

    /*
       До 2024 — используем стандартный факт.
       С 2025 — подставляем факт старого контура.
    */
    ROUND(
        IF(
            p.DDATE >= '2025-01-01',
            mo.FACT_MARKETING_OLD,
            f.FACT
        ),
    0) AS FACT,

    ROUND(FACT / 1000000, 1) AS FACT_MLN

FROM MARKETING_OLD_PLAN p

LEFT JOIN MARKETING_NEW_FACT f
    ON p.DDATE = f.DDATE 

LEFT JOIN MARKETING_OLD_FACT_2025 mo
    ON mo.DDATE = f.DDATE
'''

INSERT_BDR_TABLE = '''
INSERT INTO dwh_prod.kpi_bdr_plan_fact

WITH

/* 
   Операционная прибыль (новый контур).
   Используется для:
   - Плана (полностью)
   - Факта по отдельным подразделениям,
     где кредит-ноты не учитываются.
*/

OPERATION_PROFIT_NEW AS
(
    WITH

    cte_report AS 
    (
        SELECT *
        FROM finance_mart.management_report rep
        LEFT JOIN finance_mart.management_structure org
            ON rep.ID_CFO = org.ID_CFO
        WHERE
            CFO_level1 = 'Оптовое бизнес-направление'
            AND `DATE` >= '2025-01-01'
    ),

    /* ФАКТ операционной прибыли (новый контур) */
    OPERATION_PROFIT_FACT AS
    (
        SELECT 
            `DATE` AS DDATE,
            ExtTradePoint_GUID,
            SALES_SUBSPECIES,
            UNIT,
            ID_SCENARIOS_NAME AS SCENARIOS_NAME,

            ifNull(
                sumIf(
                    FACT,
                    ID_ELEMENTS = '829f482f-a4bc-11ee-8167-fc0f7d8d78c5'
                ),
            0) AS OPERATION_INCOME

        FROM cte_report cr

        LEFT JOIN dwh_prod.channel_dictionary ch
            ON ch.GUID_UNIT = cr.ExtTradePoint_GUID

        WHERE 
            YEAR(DDATE) >= '2025'
            AND ID_SCENARIOS_NAME = 'FACT'
            AND ID_REPORTS = '829f471a-a4bc-11ee-8167-fc0f7d8d78c5'
            AND ID_ELEMENTS IN (
                '829f482f-a4bc-11ee-8167-fc0f7d8d78c5'
            )

        GROUP BY 
            DDATE,
            SALES_SUBSPECIES,
            UNIT,
            ExtTradePoint_GUID,
            ID_SCENARIOS_NAME
    ),

    /* ПЛАН операционной прибыли */
    OPERATION_PROFIT_PLAN AS
    (
        SELECT 
            `DATE` AS DDATE,
            ExtTradePoint_GUID,
            SALES_SUBSPECIES,
            UNIT,
            ID_SCENARIOS_NAME AS SCENARIOS_NAME,

            ifNull(
                sumIf(
                    PLAN,
                    ID_ELEMENTS = '829f482f-a4bc-11ee-8167-fc0f7d8d78c5'
                ),
            0) AS OPERATION_INCOME

        FROM cte_report cr

        LEFT JOIN dwh_prod.channel_dictionary ch
            ON ch.GUID_UNIT = cr.ExtTradePoint_GUID

        WHERE 
            YEAR(DDATE) >= '2025'
            AND ID_SCENARIOS_NAME = 'PLAN'
            AND ID_REPORTS = '829f471a-a4bc-11ee-8167-fc0f7d8d78c5'
            AND ID_ELEMENTS IN (
                '829f482f-a4bc-11ee-8167-fc0f7d8d78c5'
            )

        GROUP BY 
            DDATE,
            SALES_SUBSPECIES,
            UNIT,
            ExtTradePoint_GUID,
            ID_SCENARIOS_NAME
    ),

    /* Объединяем план + факт */
    PLAN_FACT_OPERATION_PROFIT AS
    (
        SELECT *
        FROM OPERATION_PROFIT_FACT
        WHERE UNIT != 'Прочие ЦФО'

        UNION ALL

        SELECT *
        FROM OPERATION_PROFIT_PLAN
        WHERE UNIT != 'Прочие ЦФО'
    ),

    /* Назначение KPI и должностей */
    OPERATION_INCOME_NO_GROUP AS
    (
        SELECT
            DDATE,

            arrayJoin([
                'Операционная прибыль Коммерческие продажи',
                'Операционная прибыль Дистрибуция',
                'Операционная прибыль Логистические услуги',
                'Операционная прибыль'
            ]) AS NAME_KPI,

            arrayJoin([
                'Commercial Director Region A',
                'Commercial Director Region B',
                'Budget Sales Director',
                'Equipment & Chemicals Sales Director',
                'Logistics Sales Manager',
                'Procurement Director',
                'Marketing Director'
            ]) AS POST,

            SCENARIOS_NAME,

            multiIf(
                SALES_SUBSPECIES = 'channel_region_a',
                OPERATION_INCOME,

                SALES_SUBSPECIES = 'channel_region_b',
                OPERATION_INCOME,

                SALES_SUBSPECIES = 'channel_distributors',
                OPERATION_INCOME,

                SALES_SUBSPECIES = 'logistics_services',
                OPERATION_INCOME,

                0
            ) AS FACT_PLAN

        FROM PLAN_FACT_OPERATION_PROFIT pfop
    )

    /* Агрегация */
    SELECT
        DDATE,
        NAME_KPI,
        POST,
        ROUND(sumIf(FACT_PLAN, SCENARIOS_NAME='FACT'),0) AS VALUE,
        ROUND(sumIf(FACT_PLAN, SCENARIOS_NAME='PLAN'),0) AS PLAN

    FROM OPERATION_INCOME_NO_GROUP
    GROUP BY DDATE, NAME_KPI, POST
),

/*
   Старый контур операционной прибыли.
   Используется для подразделений,
   где KPI считается с учетом кредит-нот.
*/

OPERATING_PROFIT_OLD AS
(
    SELECT
        DDATE,

        multiIf(
            UNIT='Budget Sales Department',
            'Операционная прибыль',

            UNIT='Commercial Sales Region B',
            'Операционная прибыль',

            UNIT='Commercial Sales Region A',
            'Операционная прибыль Коммерческие продажи',

            UNIT='Distribution Sales',
            'Операционная прибыль Дистрибуция',

            UNIT='Logistics Services',
            'Операционная прибыль Логистические услуги',

            '-'
        ) AS NAME_KPI,

        multiIf(
            UNIT='Budget Sales Department',
            'Budget Sales Director',

            UNIT='Commercial Sales Region B',
            'Commercial Director Region B',

            UNIT='Commercial Sales Region A',
            'Commercial Director Region A',

            UNIT='Distribution Sales',
            'Commercial Director Region A',

            UNIT='Logistics Services',
            'Logistics Sales Manager',

            '-'
        ) AS POST,

        OPERATING_PROFIT_OLD

    FROM external_mart.operating_profit_legacy

    WHERE
        SCENARIOS_NAME = 'FACT'
        AND POST != '-'
        AND DDATE >= '2025-01-01'
)

/* Финальное объединение */

SELECT
    onp.DDATE,
    onp.NAME_KPI,
    onp.POST,

    IF(
        opo.OPERATING_PROFIT_OLD IS NOT NULL,
        opo.OPERATING_PROFIT_OLD,
        onp.VALUE
    ) AS VALUE,

    onp.PLAN

FROM OPERATION_PROFIT_NEW onp

LEFT JOIN OPERATING_PROFIT_OLD opo
    ON onp.DDATE = opo.DDATE
    AND onp.NAME_KPI = opo.NAME_KPI
    AND onp.POST = opo.POST
'''

INSERT_ROW_POINT_PRICE_TABLE = '''
INSERT INTO dwh_prod.kpi_row_point_cost (
    DDATE,
    POST,
    NAME_KPI,
    DISTRICT,
    BDR_VALUE,
    BDR_VALUE_ROUND,
    COUNT_VALUE,
    COUNT_VALUE_ROUND,
    COST
)

WITH

/* 
   Блок БДР.
   Здесь собираем фактические операционные расходы,
   которые далее используются для расчета стоимости строки
   и стоимости обслуживания точки.
*/

BDR_DATA AS (
    SELECT
        DDATE,
        POST,

        /* Вертикализация показателей */
        arrayJoin([
            'Выполнение плана стоимости строки',
            'Выполнение плана стоимости обслуживания точки'
        ]) AS NAME_KPI,

        multiIf(
            NAME_KPI = 'Выполнение плана стоимости строки',
            ROW_FACT,

            NAME_KPI = 'Выполнение плана стоимости обслуживания точки',
            DOT_FACT,

            0
        ) AS VALUE

    FROM (
        SELECT
            toStartOfMonth(DATASET.`DATE`) AS DDATE,

            /* Назначение руководителей дивизионов */
            multiIf(
                DATASET.NAME_CFO IN (
                    'Logistics South Unit 1',
                    'Logistics South Unit 2',
                    'Logistics South Unit 3'
                ),
                'Logistics Director South',

                DATASET.NAME_CFO IN (
                    'Logistics Center Unit 1',
                    'Logistics Center Unit 2',
                    'Logistics Center Unit 3'
                ),
                'Logistics Director Center',

                'Invalid Value'
            ) AS POST,

            /* Стоимость строк */
            toInt64(
                ifNull(sumIf(
                    DATASET.FACT,
                    DATASET.NAME_CFO IN (
                        'Warehouse Operations 1',
                        'Warehouse Operations 2',
                        'Warehouse Operations 3'
                    )
                ),0)
            ) AS ROW_FACT,

            /* Стоимость точек */
            toInt64(
                ifNull(sumIf(
                    DATASET.FACT,
                    DATASET.NAME_CFO IN (
                        'Transport Operations 1',
                        'Transport Operations 2',
                        'Transport Operations 3'
                    )
                ),0)
            ) AS DOT_FACT

        FROM finance_mart.operational_expenses DATASET

        WHERE
            DATASET.NAME_ELEMENTS_level1 = 'Operating Expenses'
            AND DATASET.NAME_ELEMENTS_level2 <> 'Transport Procurement Costs'
            AND DATASET.ID_REPORTS = '829f471a-a4bc-11ee-8167-fc0f7d8d78c5'
            AND DATASET.`DATE` >= '2023-01-01'
            AND POST <> 'Invalid Value'

        GROUP BY
            DDATE,
            POST
    )
),

/*
   Блок операционных объемов.
   Источник — внешняя система логистической аналитики (Oracle).
   Содержит:
   - Кол-во строк
   - Кол-во обслуженных точек
*/

ORACLE_DATA AS (
    SELECT
        toDate(DDATE) AS DDATE,
        POST,
        NAME_KPI,
        toFloat64(VALUE) AS VALUE

    FROM jdbc(
        'external_logistics_db',

        $smth$

        /* Кол-во строк */
        SELECT
            TRUNC(ss.DDATE,'MONTH') AS DDATE,

            CASE
                WHEN ss.depts = 15
                THEN 'Logistics Director Center'
                WHEN ss.depts = 26
                THEN 'Logistics Director South'
            END AS POST,

            'Выполнение плана стоимости строки' AS NAME_KPI,
            SUM(ss.cnt_lst) AS VALUE

        FROM logistics.sales_statistics ss

        WHERE
            ss.depts IN (15,26)
            AND ss.ddate >= TO_DATE('2023-01-01','YYYY-MM-DD')
            AND ss.ddate <= SYSDATE

        GROUP BY
            CASE
                WHEN ss.depts = 15
                THEN 'Logistics Director Center'
                WHEN ss.depts = 26
                THEN 'Logistics Director South'
            END,
            TRUNC(ss.DDATE,'MONTH')

        UNION ALL

        /* Кол-во обслуженных точек */
        SELECT
            TRUNC(DDATE,'MONTH') AS DDATE,
            POST,
            NAME_KPI,
            SUM(TOTAL_ROWS) AS VALUE

        FROM (
            SELECT
                d.ddate1 AS DDATE,

                CASE
                    WHEN d.depts = 15 AND d.storage IN (36,39)
                    THEN 'Logistics Director South'
                    ELSE 'Logistics Director Center'
                END AS POST,

                'Выполнение плана стоимости обслуживания точки'
                    AS NAME_KPI,

                COUNT(DISTINCT c.full_name) AS TOTAL_ROWS

            FROM logistics.documents d
            JOIN logistics.customers c
                ON d.customers = c.customers

            WHERE
                d.dtype = 6051
                AND d.dstate IN (20110,20112)
                AND d.depts IN (15,26)
                AND d.ddate1 >= TO_DATE('2023-01-01','YYYY-MM-DD')
                AND d.ddate1 <= SYSDATE

            GROUP BY
                POST,
                d.ddate1
        )

        GROUP BY
            TRUNC(DDATE,'MONTH'),
            POST,
            NAME_KPI

        $smth$
    )
)

/* Финальный расчет */

SELECT
    COALESCE(BDR_DATA.DDATE, ORACLE_DATA.DDATE) AS DDATE,
    COALESCE(BDR_DATA.POST, ORACLE_DATA.POST) AS POST,
    COALESCE(BDR_DATA.NAME_KPI, ORACLE_DATA.NAME_KPI) AS NAME_KPI,

    multiIf(
        POST ILIKE '%Center%',
        'Center',
        POST ILIKE '%South%',
        'South',
        'Other'
    ) AS DISTRICT,

    nullIf(BDR_DATA.VALUE,0) AS BDR_VALUE,
    ROUND(BDR_VALUE / 1000000,1) AS BDR_VALUE_ROUND,

    nullIf(ORACLE_DATA.VALUE,0) AS COUNT_VALUE,

    nullIf(
        multiIf(
            NAME_KPI ILIKE '%точк%',
            ROUND(COUNT_VALUE / 1000,1),

            NAME_KPI ILIKE '%строк%',
            ROUND(COUNT_VALUE / 1000,0),

            NULL
        ),
    0) AS COUNT_VALUE_ROUND,

    nullIf(
        ROUND(
            divide(BDR_DATA.VALUE, ORACLE_DATA.VALUE),
        2),
    0) AS COST

FROM BDR_DATA

FULL JOIN ORACLE_DATA
    ON ORACLE_DATA.DDATE = BDR_DATA.DDATE
    AND ORACLE_DATA.NAME_KPI = BDR_DATA.NAME_KPI
    AND ORACLE_DATA.POST = BDR_DATA.POST

ORDER BY
    POST,
    NAME_KPI,
    DDATE
'''

INSERT_LEGENDS_TABLE = '''
INSERT INTO dwh_prod.kpi_legends_dictionary (
    POST,
    NAME_KPI,
    COLOR,
    LEGEND
)

-- Таблица легенд KPI:
-- Формирует цветовые зоны:
--   • Допустимый уровень
--   • Целевой уровень
--   • Агрессивный уровень

WITH BASE AS
(
    SELECT 
        POST,
        NAME_KPI,
        ACCEPTABLE,
        TARGET,
        AGGRESSIVE,
        toInt8(IS_OPEN) AS IS_OPEN
    FROM dwh_prod.kpi_thresholds_table
    WHERE DDATE >= '2025-01-01'
)

-- 🔴 Красная зона
SELECT DISTINCT
    POST,
    NAME_KPI,
    'red' AS COLOR,

    toString(
        IF(
            NAME_KPI IN ('inventory_turnover_days'),

            CONCAT(' > ', TARGET),

            IF(
                NAME_KPI IN (
                    'field_force_growth_annual_execution',
                    'field_force_growth_quarter_execution'
                ),

                CONCAT(' < ', ACCEPTABLE),

                CONCAT(' < ', ROUND(ACCEPTABLE * 100))
            )
        )
    ) AS LEGEND

FROM BASE

UNION ALL

-- 🟡 Желтая зона
SELECT DISTINCT
    POST,
    NAME_KPI,
    'yellow' AS COLOR,

    toString(
        IF(
            NAME_KPI = 'inventory_turnover_days',

            CONCAT(TARGET, ' ≤ k < ', ACCEPTABLE),

            CONCAT(
                IF(
                    NAME_KPI IN (
                        'field_force_growth_annual_execution',
                        'field_force_growth_quarter_execution'
                    ),
                    ACCEPTABLE,
                    ROUND(ACCEPTABLE * 100)
                ),
                ' ≤ k < ',
                IF(
                    NAME_KPI IN (
                        'field_force_growth_annual_execution',
                        'field_force_growth_quarter_execution'
                    ),
                    TARGET,
                    ROUND(TARGET * 100)
                )
            )
        )
    ) AS LEGEND

FROM BASE

UNION ALL

-- 🟢 Зеленая зона (целевой → агрессивный)
SELECT DISTINCT
    POST,
    NAME_KPI,
    'green' AS COLOR,

    toString(
        IF(
            NAME_KPI = 'inventory_turnover_days',

            CONCAT(AGGRESSIVE, ' ≤ k < ', TARGET),

            CONCAT(
                IF(
                    NAME_KPI IN (
                        'field_force_growth_annual_execution',
                        'field_force_growth_quarter_execution'
                    ),
                    TARGET,
                    ROUND(TARGET * 100)
                ),
                ' ≤ k < ',
                IF(
                    NAME_KPI IN (
                        'field_force_growth_annual_execution',
                        'field_force_growth_quarter_execution'
                    ),
                    AGGRESSIVE,
                    ROUND(AGGRESSIVE * 100)
                )
            )
        )
    ) AS LEGEND

FROM BASE
WHERE AGGRESSIVE IS NOT NULL
  AND AGGRESSIVE != 9999


UNION ALL

-- 🟢 Зеленая зона (без агрессивного плана, закрытый KPI)
SELECT DISTINCT
    POST,
    NAME_KPI,
    'green' AS COLOR,

    toString(
        IF(
            NAME_KPI IN (
                'field_force_growth_annual_execution',
                'field_force_growth_quarter_execution',
                'inventory_turnover_days'
            ),
            TARGET,
            ROUND(TARGET * 100)
        )
    ) AS LEGEND

FROM BASE
WHERE (AGGRESSIVE IS NULL OR AGGRESSIVE = 9999)
  AND IS_OPEN = 0


UNION ALL

-- 🟢 Зеленая зона (открытый KPI)
SELECT DISTINCT
    POST,
    NAME_KPI,
    'green' AS COLOR,

    toString(
        multiIf(
            NAME_KPI = 'inventory_turnover_days',
            CONCAT(' ≤ ', ACCEPTABLE),

            NAME_KPI IN (
                'field_force_growth_annual_execution',
                'field_force_growth_quarter_execution'
            ),
            CONCAT(' ≥ ', TARGET),

            CONCAT(' ≥ ', ROUND(TARGET * 100))
        )
    ) AS LEGEND

FROM BASE
WHERE (AGGRESSIVE IS NULL OR AGGRESSIVE = 9999)
  AND IS_OPEN = 1


UNION ALL

-- 🔵 Синяя зона (агрессивный план, закрытый KPI)
SELECT DISTINCT
    POST,
    NAME_KPI,
    'blue' AS COLOR,

    toString(
        IF(
            NAME_KPI IN (
                'field_force_growth_annual_execution',
                'field_force_growth_quarter_execution',
                'inventory_turnover_days'
            ),
            AGGRESSIVE,
            ROUND(AGGRESSIVE * 100)
        )
    ) AS LEGEND

FROM BASE
WHERE (AGGRESSIVE IS NOT NULL OR AGGRESSIVE != 9999)
  AND IS_OPEN = 0


UNION ALL

-- 🔵 Синяя зона (агрессивный план, открытый KPI)
SELECT DISTINCT
    POST,
    NAME_KPI,
    'blue' AS COLOR,

    toString(
        multiIf(
            NAME_KPI = 'inventory_turnover_days',
            CONCAT(' ≤ ', AGGRESSIVE),

            NAME_KPI IN (
                'field_force_growth_annual_execution',
                'field_force_growth_quarter_execution'
            ),
            CONCAT(' ≥ ', AGGRESSIVE),

            CONCAT(' ≥ ', ROUND(AGGRESSIVE * 100))
        )
    ) AS LEGEND

FROM BASE
WHERE (AGGRESSIVE IS NOT NULL OR AGGRESSIVE != 9999)
  AND IS_OPEN = 1
'''

def refill_actual_data_crm_table():
    """
    Удаляем записи с максимальной датой загрузки
    и вставляем обновленные данные
    (план / факт / веса / пороги KPI).
    """

    client = _get_client()

    # Очистка временной таблицы
    TRUNCATE_TEMP_CRM = '''
        TRUNCATE TABLE dwh_prod.kpi_crm_integration_tmp
    '''

    # Заполнение временной таблицы актуализированными данными
    INSERT_TEMP_CRM = '''
        INSERT INTO dwh_prod.kpi_crm_integration_tmp
        SELECT 
            b.DDATE,
            b.NAME_KPI,
            b.POST,
            b.DATE_TYPE,
            b.INDICATOR_TYPE,
            b.PLAN_IS_HANDLE,
            b.FACT_IS_HANDLE,
            b.IS_OPEN,
            b.MEASURE,

            ifNull(
                IF(
                    PLAN_IS_HANDLE = 0
                    AND b.DDATE >= '2025-01-01',
                    r.PLAN,
                    b.PLAN
                ),
            0) AS PLAN,

            ifNull(
                IF(
                    FACT_IS_HANDLE = 0
                    AND b.DDATE >= '2025-01-01',
                    r.FACT,
                    b.FACT
                ),
            0) AS FACT,

            WEIGHT,
            ACCEPTABLE,
            TARGET,
            AGGRESSIVE,
            COMMENTS,
            RESTRICT

        FROM dwh_prod.kpi_crm_integration b

        LEFT JOIN dwh_prod.kpi_thresholds_table r
            ON  b.DDATE = r.DDATE
            AND b.POST = r.POST
            AND b.NAME_KPI = r.NAME_KPI

        WHERE toDateTime(CREATED_AT) IN (
            SELECT max(CREATED_AT)
            FROM dwh_prod.kpi_crm_integration
        )
    '''

    # Удаляем последнюю версию данных
    ALTER_CRM_TABLE = '''
        ALTER TABLE dwh_prod.kpi_crm_integration
        DELETE WHERE toDateTime(CREATED_AT) IN (
            SELECT max(CREATED_AT)
            FROM dwh_prod.kpi_crm_integration
        )
    '''

    # Вставляем обновленные данные
    INSERT_CRM_TABLE = '''
        INSERT INTO dwh_prod.kpi_crm_integration
        SELECT 
            now() AS CREATED_AT,
            t.*
        FROM dwh_prod.kpi_crm_integration_tmp t
    '''

    # Шаги обновления

    client.execute(TRUNCATE_TEMP_CRM)

    client.execute(INSERT_TEMP_CRM)

    client.execute(ALTER_CRM_TABLE)

    client.execute(INSERT_CRM_TABLE)


def _get_client() -> Client:
    '''
    Возвращяет Client для CH, в зависимости от OS
    '''
    if os.name == 'nt':
        return Client(
            host='HOST',
            user='USER',
            password='PASSW',
        )
    else:
        return ClickHouseHook(
            clickhouse_conn_id='clickhouse_opt',
        ).get_conn()

def _convert_excel_to_query(
        file_path: str,
        sheet_name: str,
) -> str:
    '''
    Читает Excel-файл и формирует SQL-запрос
    в формате SELECT … FROM VALUES …

    Используется как вспомогательная функция
    для последующей загрузки данных в DWH.

    ## Параметры:
    * file_path — путь к Excel-файлу
    * sheet_name — имя листа
    '''

    data = pd.read_excel(
        io=file_path,
        sheet_name=sheet_name,
    ).replace(np.nan, None)

    return 'SELECT\n    {columns}\nFROM VALUES (\n    {values}\n)'.format(
        values=',\n    '.join(
            map(
                str,
                map(
                    tuple,
                    data.values.tolist(),
                )
            )
        ).replace('None', 'NULL'),

        columns=',\n    '.join([
            'c%d AS `%s`' % (index + 1, column_name)
            for index, column_name in enumerate(data.columns)
        ]),
    )


def refill_from_excel_table(
        file_path: str,
        sheet_name: str,
        table_name: str,
        query: str,
) -> None:
    '''
    Полное перезаполнение таблицы из Excel-файла.

    Используется для загрузки:
    - справочников
    - KPI-порогов
    - весов
    - ручных корректировок

    ## Параметры:
    * file_path — путь к Excel
    * sheet_name — лист Excel
    * table_name — таблица в DWH
    * query — SQL-шаблон вставки
    '''

    excel_sql = _convert_excel_to_query(
        file_path=file_path,
        sheet_name=sheet_name,
    )

    refill_table(
        insert_query=query % excel_sql,
        table_name=table_name,
        truncate=True,
    )


def refill_table(
        insert_query: str,
        table_name: str,
        truncate: bool = False,
        optimize: bool = False,
) -> None:
    '''
    Универсальная функция перезаполнения таблиц.

    Возможны два режима:

    • TRUNCATE → полная очистка перед загрузкой
    • OPTIMIZE → оптимизация после загрузки

    ## Параметры:
    * insert_query — SQL вставки
    * table_name — имя таблицы
    * truncate — очистка перед загрузкой
    * optimize — оптимизация после загрузки
    '''

    assert sum([truncate, optimize]) == 1, \
        'Нужно выбрать или truncate или optimize'

    client = _get_client()

    try:
        if truncate:
            client.execute(
                'TRUNCATE TABLE dwh_prod.%s' % table_name
            )

        client.execute(insert_query)

        if optimize:
            client.execute(
                'OPTIMIZE TABLE dwh_prod.%s' % table_name
            )

    except Exception as e:
        raise Exception(
            'Ошибка загрузки таблицы %s' % table_name
        ) from e


def parse_comment(comment):
    """
    Парсинг текстовых комментариев KPI.

    Извлекает значения показателей по периодам:
    • 1кв / 2кв / 3кв / 4кв
    • Год

    Ожидаемый шаблон внутри комментария:

    1кв:
    - Показатель: {…}; Значение: {…}

    Возвращает список словарей.
    """

    result = []

    # Убираем неразрывные пробелы
    comment = comment.replace('\xa0', ' ')

    # Ищем блоки кварталов / года (без учета регистра)
    quarter_blocks = re.findall(
        r'(\dкв|год):\s*((?:.|\n)*?)(?=(?:\dкв|год):|\Z)',
        comment,
        re.IGNORECASE
    )

    for quarter, block in quarter_blocks:
        matches = re.findall(
            r'-\s*Показатель:\s*{(.*?)};\s*Значение:\s*{(.*?)}',
            block,
            flags=re.DOTALL
        )

        for pokazatel, value in matches:
            result.append({
                "PERIOD": quarter.strip().lower(),
                "POKAZATEL": pokazatel.strip(),
                "VALUE": value.strip()
            })

    return result


def insert_parsed_data_to_dwh():
    """
    Загружает распарсенные KPI-ограничения
    из текстовых комментариев CRM
    в витрину DWH.
    """

    client = _get_client()

    QUERY_PARSER = '''
        SELECT
            NAME_KPI,
            POST,
            COMMENTS
        FROM dwh_prod.kpi_crm_integration
        WHERE
            CREATED_AT = (
                SELECT MAX(CREATED_AT)
                FROM dwh_prod.kpi_crm_integration
            )
            AND DDATE >= '2025-01-01'
            AND COMMENTS NOT IN ('-', '- ', ' -', ' - ')
        GROUP BY
            1, 2, 3
    '''

    # Получаем данные
    data = client.execute(QUERY_PARSER)

    parsed_rows = []

    for name_kpi, post, comment in data:
        parsed = parse_comment(comment)

        for row in parsed:
            parsed_rows.append({
                "NAME_KPI": name_kpi,
                "POST": post,
                "PERIOD": row["PERIOD"],
                "POKAZATEL": row["POKAZATEL"],
                "VALUE": str(row["VALUE"]),
            })

    df = pd.DataFrame(parsed_rows)

    # Транспонирование PERIOD → колонки
    df_transpon = df.pivot_table(
        index=['NAME_KPI', 'POST', 'POKAZATEL'],
        columns='PERIOD',
        values='VALUE',
        aggfunc='first'
    ).reset_index()

    # Переименование периодов
    rename_map = {
        '1кв': 'Q1',
        '2кв': 'Q2',
        '3кв': 'Q3',
        '4кв': 'Q4',
        'год': 'YEAR'
    }

    df_transpon = df_transpon.rename(
        columns={
            k: v for k, v in rename_map.items()
            if k in df_transpon.columns
        }
    )

    # Гарантируем наличие всех колонок
    for col in ['Q1', 'Q2', 'Q3', 'Q4', 'YEAR']:
        if col not in df_transpon.columns:
            df_transpon[col] = ''

    # Упорядочиваем колонки
    desired_order = [
        'NAME_KPI',
        'POST',
        'POKAZATEL',
        'Q1',
        'Q2',
        'Q3',
        'Q4',
        'YEAR'
    ]

    existing_order = [
        col for col in desired_order
        if col in df_transpon.columns
    ]

    df_transpon = df_transpon[existing_order]

    # Убираем NaN
    df_transpon = df_transpon.fillna('')

    # Подготовка к вставке
    data_to_insert = [
        tuple(x)
        for x in df_transpon.values
    ]

    TRUNCATE_QUERY = '''
        TRUNCATE TABLE dwh_prod.kpi_kpi_limits_parsed
    '''

    insert_query = '''
        INSERT INTO dwh_prod.kpi_kpi_limits_parsed
        (NAME_KPI, POST, POKAZATEL, Q1, Q2, Q3, Q4, YEAR)
        VALUES
    '''

    client.execute(TRUNCATE_QUERY)

    client.execute(
        insert_query,
        data_to_insert
    )

    def INSERT_ROWS_TABLE_DEF():
        client = _get_client()

        # Удаляем данные за 2025+
        client.execute(ALTER_ROWS_TABLE)

        # Вставляем обновленные данные
        client.execute(INSERT_ROWS_TABLE)

    # ---------------------------
    # Локальный запуск (Windows)
    # ---------------------------

    if os.name == 'nt':

        # Последовательное выполнение ETL-тасков

        # Загрузка план/факт по поставщикам
        refill_table(
            insert_query=INSERT_PLAN_FACT_BY_CONCERN,
            table_name='kpi_plan_fact_by_partners',
            optimize=True,
        )

        # Стоимость строки / точки
        refill_table(
            insert_query=INSERT_ROW_POINT_PRICE_TABLE,
            table_name='kpi_logistics_cost',
            truncate=True,
        )

        # KPI строки (пороговые значения)
        refill_table(
            insert_query=INSERT_ROWS_TABLE,
            table_name='kpi_thresholds_table',
            optimize=True,
        )

        # Легенды KPI
        refill_table(
            insert_query=INSERT_LEGENDS_TABLE,
            table_name='kpi_legends_dictionary',
            truncate=True,
        )

        # Парсинг текстовых ограничений KPI
        insert_parsed_data_to_dwh()


    # ---------------------------
    # Оркестрация Airflow
    # ---------------------------

    else:
        from airflow import DAG
        from airflow.providers.standard.operators.python import PythonOperator
        from airflow_clickhouse_plugin.hooks.clickhouse import ClickHouseHook

        with DAG(
                dag_id='kpi_performance_pipeline',

                schedule_interval='0 */2 * * *',

                start_date=datetime.datetime(2024, 6, 14),

                tags=[
                    'dwh',
                    'kpi',
                    'finance',
                    'integration'
                ],

                catchup=False,

                access_control=dict(
                    analytics_role={
                        'can_read',
                        'can_edit',
                        'can_delete'
                    },
                ),

                default_args=dict(
                    owner='Vasilchenko_N',
                    email='data-team@company.com',
                    email_on_failure=True,
                    depends_on_past=False,
                    retries=3,
                    retry_delay=datetime.timedelta(minutes=10),
                ),

        ) as dag:

            # ---------------- KPI BDR ----------------

            dag_INSERT_BDR_TABLE = PythonOperator(
                task_id='optimise_insert_bdr_kpi',

                python_callable=refill_table,

                op_kwargs=dict(
                    insert_query=INSERT_BDR_TABLE,
                    table_name='kpi_bdr_plan_fact',
                    optimize=True,
                ),
            )

            # -------- План / факт по поставщикам --------

            dag_INSERT_PLAN_FACT = PythonOperator(
                task_id='insert_plan_fact_partners',

                python_callable=refill_table,

                op_kwargs=dict(
                    insert_query=INSERT_PLAN_FACT_BY_CONCERN,
                    table_name='kpi_plan_fact_by_partners',
                    optimize=True,
                ),
            )

            # ---------------- Маркетинг ----------------

            dag_MARKETING = PythonOperator(
                task_id='insert_marketing_kpi',

                python_callable=refill_table,

                op_kwargs=dict(
                    insert_query=INSERT_MARKETING_TABLE,
                    table_name='kpi_marketing_plan_fact',
                    truncate=True
                ),
            )

            # -------- Стоимость логистики --------

            dag_LOGISTICS_COST = PythonOperator(
                task_id='insert_logistics_cost',

                python_callable=refill_table,

                op_kwargs=dict(
                    insert_query=INSERT_ROW_POINT_PRICE_TABLE,
                    table_name='kpi_logistics_cost',
                    truncate=True,
                ),
            )

            # -------- KPI пороги --------

            dag_THRESHOLDS = PythonOperator(
                task_id='alter_insert_thresholds',

                python_callable=INSERT_ROWS_TABLE_DEF,
            )

            # -------- Легенды KPI --------

            dag_LEGENDS = PythonOperator(
                task_id='insert_kpi_legends',

                python_callable=refill_table,

                op_kwargs=dict(
                    insert_query=INSERT_LEGENDS_TABLE,
                    table_name='kpi_legends_dictionary',
                    truncate=True,
                ),
            )

            # -------- Интеграция CRM --------

            dag_CRM_SYNC = PythonOperator(
                task_id='sync_crm_kpi_data',

                python_callable=refill_actual_data_crm_table,
            )

            # -------- Парсинг текстовых KPI --------

            dag_PARSE_LIMITS = PythonOperator(
                task_id='parse_kpi_text_limits',

                python_callable=insert_parsed_data_to_dwh,
            )


# ПОСЛЕДОВАТЕЛЬНОСТЬ СЛЕДУЮЩАЯ. Добавляются данные в таблицу БДР_table и оптимизируются -> Далее добавлятся  планы и факты по концернам и оптимизируются -> Обновляется таблица MARKETING
# -> Перезаписывается таблица со стоимостью строки и точки -> Заливается 2025 год в таблицу с общими данными для KPI -> Перезаполняется таблица BITRIX_TABLE (добавляются автоматически значения из БДР (опер приб и маркетинг))
