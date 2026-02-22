import time
from datetime import date, datetime, timedelta
import calendar
import os

import pandas as pd
from clickhouse_driver import Client
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter



Q_CATEGORY_REPORT = '''
WITH 
(
'{start_prev_date}' AS START_PREV_DATE,
'{end_prev_date}' AS END_PREV_DATE,
'{start_curr_date}' AS START_CURR_DATE,
'{end_curr_date}' AS END_CURR_DATE,
({subspecies}) AS SUBSPECIES
),

-- ищем доли канала среди всех продаж по позиции отдельно
share_sales_2023 as ( 
	select 
		MEDS.SIMILARS_CODE as SIMILARS_CODE,
		MEDS.CONCERN_NAME AS CONCERN_NAME,
		sumIf(SUM_SALES_SNDS::Float64, SALES_SUBSPECIES = 'channel_region_b') as sum_region_b,
		sumIf(SUM_SALES_SNDS::Float64, SALES_SUBSPECIES = 'channel_region_a') as sum_region_a,
		sumIf(SUM_SALES_SNDS::Float64, SALES_SUBSPECIES = 'channel_distributors') as sum_distributors,
		sum(SUM_SALES_SNDS::Float64) as sum_all
	from dwh_prod.sales_transactions SALES
	join dwh_prod.product_reference_view MEDS
		ON SALES.MEDS = MEDS.MEDS
	WHERE DTYPE = 6051
	AND DDATE BETWEEN START_PREV_DATE and END_PREV_DATE
	AND SALES_SUBSPECIES IN 
        ('channel_region_b','channel_region_a','channel_distributors')
	GROUP BY 1,2
),

share_sales_2024 as ( 
	select 
		MEDS.SIMILARS_CODE,
		MEDS.CONCERN_NAME,
		sumIf(SUM_SALES_SNDS::Float64, SALES_SUBSPECIES = 'channel_region_b') as sum_region_b,
		sumIf(SUM_SALES_SNDS::Float64, SALES_SUBSPECIES = 'channel_region_a') as sum_region_a,
		sumIf(SUM_SALES_SNDS::Float64, SALES_SUBSPECIES = 'channel_distributors') as sum_distributors,
		sum(SUM_SALES_SNDS::Float64) as sum_all
	from dwh_prod.sales_transactions SALES
	join dwh_prod.product_reference_view MEDS
		ON SALES.MEDS = MEDS.MEDS
	WHERE DTYPE = 6051
	AND DDATE BETWEEN START_CURR_DATE and END_CURR_DATE
	AND SALES_SUBSPECIES IN 
        ('channel_region_b','channel_region_a','channel_distributors')
	GROUP BY 1,2
),

GROUP_2023 AS
(
	SELECT DISTINCT 
		   SALES.DDATE  `Дата`,
		   MEDS.SIMILARS_CODE `Код товара`, 
		   MEDS.MED_NAME  `Наименование`,
		   MEDS.PRODUCER_NAME  `Производитель`,
		   MEDS.CONCERN_NAME  `Концерн`,
		   MEDS.BRAND_NAME   `Бренд`,
		   MEDS.GOODS_ROZN_CFO   `Ассортимент Retail`,
		   MEDS.GOODS_COM_CFO  `Ассортимент Region A`,
		   MEDS.GOODS_COM_UFO  `Ассортимент Region B`,
		   FIX_ROZN  `External Procurement Assortment`,
		   MEDS.GOODS_GROUP `Товарная группа`,
		   MEDS.GOODS_CATEGORY  `Товарная категория`,
		   MEDS.GOODS_SUBCATEGORY  `Товарная подкатегория`,
		   MEDS.MNN  `МНН`,
		   MEDS.VITAL_MED  `Признак ЖВ`,
		   MEDS.OTC_RX  `Регистрация`,
		   MEDS.NORMA  `Норма отпуска`, 
		   MEDS.STM   `Private Label`,
		   VMT_SIGN  `VMT`,
		   FIX_IRIS  `Fixed Assortment`,
		   GROUP_NAME `Business Unit`,
		   `Supplier Avg Price A`,
		   `Supplier Avg Price B`,

		   (sh.sum_region_b/sh.sum_all)*100 
                `Доля канала Region B`,
		   (sh.sum_region_a/sh.sum_all)*100 
                `Доля канала Region A`,
		   (sh.sum_distributors/sh.sum_all)*100 
                `Доля канала Distributors`

	from dwh_prod.sales_transactions SALES
	join dwh_prod.product_reference_view MEDS
		ON SALES.MEDS = MEDS.MEDS

	left join  
	(
		select 					 
			  CONCERNS,
			  round(sum(if(PROVIDERS = 111111,PRICE,0) * AMOUNT) 
                    / sum(AMOUNT),1)  
                    `Supplier Avg Price A`,
			  round(sum(if(PROVIDERS = 222222,PRICE,0) * AMOUNT) 
                    / sum(AMOUNT),1)  
                    `Supplier Avg Price B`
		from dwh_prod.supplier_price_registry
		where LOAD_DATE in
            (select max(LOAD_DATE)
			 from dwh_prod.supplier_price_registry) 
		AND PROVIDERS in (111111,222222)
		group by 1
	) as PROVIDERS

	ON MEDS.CONCERNS = PROVIDERS.CONCERNS
	left join share_sales_2023 sh 
		ON sh.SIMILARS_CODE = MEDS.SIMILARS_CODE 
       and sh.CONCERN_NAME = MEDS.CONCERN_NAME

	WHERE DTYPE = 1111
	AND SALES_SUBSPECIES in SUBSPECIES
	AND `Дата` BETWEEN START_PREV_DATE and END_PREV_DATE
),

CALCULATION_2023 as 
( 			
	select DISTINCT 
		   SALES.DDATE  as `Дата`,
		   SALES.SIMILARS_CODE  as `Product Code`,
		   SALES.CONCERN_NAME as `Manufacturer`,

		   r as `Sell Price per Unit`,
		   t as `Cost per Unit`,
		   SCSNDS as `Purchase Amount VAT`,
		   SCNONDS AS `Purchase Amount no VAT`,  
		   SCNDSNKSP as 
                `Purchase Amount Accounting`, 
		   SUMKSP as `Bonus Amount`,
		   KSPBONUS as `Bonus Amount 2`,
		   SUMSSNDS as `Sales Amount VAT`,
		   SUMNONDS as `Sales Amount no VAT`, 
		   PROFIT as `Gross Profit`,
		   AMM as `Units Sold`,
		   MARGIN_ON_SALES `Margin %`,
		   v as `Gross Profit per Unit`

	FROM 
	(
		select SALES.DDATE,
			   MEDS.SIMILARS_CODE,
		       MEDS.CONCERN_NAME,

			   round(sum(SUM_SALES_SNDS)/sum(AMOUNT),2) as r,
			   round(sum(SUM_COST_SNDS)/sum(AMOUNT),2) as t,
			   sum(SUM_COST_SNDS) SCSNDS,
			   sum(SUM_COST_NONDS) SCNONDS,
			   sum(SUM_COST_NONDS_NONKSP) AS SCNDSNKSP,
			   sum(SUM_KSP) SUMKSP,
			   sum(KSP_BONUS) KSPBONUS,
			   sum(SUM_SALES_SNDS) SUMSSNDS,
			   sum(SUM_SALES_NONDS) SUMNONDS,
			   sum(SUM_PROFIT) PROFIT,
			   sum(AMOUNT) AMM,

			   IF(sum(SUM_COST_NONDS)=0,0,
			      divide(sum(SUM_PROFIT),
                         sum(SUM_COST_NONDS))*100) 
                         MARGIN_ON_SALES,

			   round(
                   sum(SUM_SALES_NONDS)/sum(AMOUNT) -
                   sum(SUM_COST_NONDS)/sum(AMOUNT)
               ,2) as v

		from dwh_prod.sales_transactions SALES
		join dwh_prod.product_reference_view MEDS 
			ON SALES.MEDS = MEDS.MEDS

		WHERE DTYPE = 6051
		AND SALES_SUBSPECIES in SUBSPECIES
		AND SALES.DDATE 
            BETWEEN START_PREV_DATE and END_PREV_DATE 

		group by 1,2,3
	) as SALES
),
MARCETING_2023 as 
(					
	select 
		   DDATE,
		   CAST(SIMILARS_CODE as Nullable(Int64)) as SIMILARS_CODE,
		   CAST(CONCERN_NAME as Nullable(String)) as CONCERN_NAME,
		   sum(MARKETING) as `Marketing Support`
	from dwh_prod.marketing_support_data MARKET
	join dwh_prod.product_reference_view MEDS
		on MARKET.MEDS = MEDS.MEDS
	WHERE DDATE between START_PREV_DATE and END_PREV_DATE	
	group by 1,2,3
),

MARCETING_2024 as 
(					
	select 
		   DDATE,
		   CAST(SIMILARS_CODE as Nullable(Int64)) as SIMILARS_CODE,
		   CAST(CONCERN_NAME as Nullable(String)) as CONCERN_NAME,
		   sum(MARKETING) as `Marketing Support`
	from dwh_prod.marketing_support_data MARKET
	join dwh_prod.product_reference_view MEDS
		on MARKET.MEDS = MEDS.MEDS
	WHERE DDATE between START_CURR_DATE and END_CURR_DATE 	
	group by 1,2,3
),

DSM_2023 as 
( 					
	select 
		   DDATE,
		   CAST(SIMILARS_CODE as Nullable(Int64)) as SIMILARS_CODE,
		   CAST(CONCERN_NAME as Nullable(String)) as CONCERN_NAME,
	 	   sum(SUM_SALES) `Market Sales Amount`,
	 	   sum(AMOUNT_SALES) `Market Sales Volume`
	 from external_mart.market_sales_audit
	 WHERE REGION = 'COUNTRY_TOTAL'
	 AND DDATE between START_PREV_DATE and END_PREV_DATE	
	 group by 1,2,3
),

DSM_2024 as 
(					
	select 
		   DDATE,
		   CAST(SIMILARS_CODE as Nullable(Int64)) as SIMILARS_CODE,
		   CAST(CONCERN_NAME as Nullable(String)) as CONCERN_NAME,
	 	   sum(SUM_SALES) `Market Sales Amount`,
	 	   sum(AMOUNT_SALES) `Market Sales Volume`
	 from external_mart.market_sales_audit
	 WHERE REGION = 'COUNTRY_TOTAL'
	 AND DDATE between START_CURR_DATE and END_CURR_DATE
	 group by 1,2,3
),

YEAR_23 as  
(
	select 
		CALCULATION_2023.`Симилар` as `Симилар`,
		CALCULATION_2023.`Концерн` as `Концерн`,
		`Пентрация в МНН`,

		`Сумма продажи с НДС` / NULLIF(`Кол-во продано`,0) 
            as `Цена продажи 1 уп`,
		`Сумма покупки с НДС` / NULLIF(`Кол-во продано`,0) 
            as `Себестоимость 1 уп`,
		`Цена продажи 1 уп` - `Себестоимость 1 уп` 
            as `Валовый доход 1 уп`,

		SUM(`Сумма покупки с НДС`) as `Сумма покупки с НДС`,
		SUM(`Сумма покупки без НДС`) as `Сумма покупки без НДС`,
		SUM(`Сумма покупки без НДС без КСП (бух.)`) 
            as `Сумма покупки без НДС без КСП (бух.)`,
		SUM(`Сумма КСП`) as `Сумма КСП`,
		SUM(`Сумма КСП бонус`) as `Сумма КСП бонус`,
		SUM(`Сумма продажи с НДС`) as `Сумма продажи с НДС`,
		sum(`Сумма продажи без НДС`) as `Сумма продажи без НДС`,
		SUM(`Валовый доход без НДС`) as `Валовый доход без НДС`,
		SUM(`Кол-во продано`) as `Кол-во продано`,

		`Наименование`,
		`Производитель`,
		`Бренд`,
		`Ассортимент ТД`,
		`Ассортимент Region A`,
		`Ассортимент Region B`,
		`Ассортимент стороннего закупа`,
		`ТГ (Товарная группа)`,
		`ТК (Товарная категория)`,
		`ПК (Товарная подкатегория)`,
		`МНН`,
		`Признак ЖВ`,
		`Регистрация`,
		`Норма отпуска`,
		`СТМ/УСТМ`,
		`ВМТ`,
		`Закрепленный ассортимент ИРИС`,
		`Группа ЦО`,

		`Supplier Avg Price Region 1`,
		`Supplier Avg Price Region 2`,

		`Доля канала Region B в продажах`,
		`Доля канала Region A в продажах`,
		`Доля канала Дистрибьюция в продажах`,

		`Кол-во документов в ТГ`,
		`Кол-во документов в ТК`,
		`Кол-во документов в ТПК`,
		`Пентрация в ТГ`,
		`Пентрация в ТК`,
		`Пентрация в ТПК`,

		SUM(`Marketing Support`) as `Marketing Support`,
		SUM(`Market Sales Amount`)  as `Market Sales Amount`,
		SUM(`Market Sales Volume`) as `Market Sales Volume`,

		round(AVG(`Наценки в продажах`),2) 
            as `Наценки в продажах`

	from CALCULATION_2023

	join GROUP_2023
		ON GROUP_2023.`Симилар` = CALCULATION_2023.`Симилар`
		and CALCULATION_2023.`Концерн` = GROUP_2023.`Концерн`
		and CALCULATION_2023.`Дата` = GROUP_2023.`Дата` 

	FULL JOIN MARCETING_2023
		ON CALCULATION_2023.`Дата` = MARCETING_2023.DDATE
		and CALCULATION_2023.`Симилар` = MARCETING_2023.SIMILARS_CODE
		and CALCULATION_2023.`Концерн` = MARCETING_2023.CONCERN_NAME

	FULL JOIN DSM_2023
		ON CALCULATION_2023.`Дата` = DSM_2023.DDATE
		and CALCULATION_2023.`Симилар` = DSM_2023.SIMILARS_CODE
		and CALCULATION_2023.`Концерн` = DSM_2023.CONCERN_NAME

	group by 
        1,2,3,16,17,18,19,20,21,22,23,24,25,26,
        27,28,29,30,31,32,33,34,35,36,37,38,
        39,40,41,42,43,44
),
DOC_23 as 
(
	select 					         
			MEDS.SIMILARS_CODE as `Симилар`,
			MEDS.CONCERN_NAME  as `Концерн`,
			count(DISTINCT DOC) `Документы с продуктом`,
			COUNT(DISTINCT PAYER) `Количество клиентов`,
			count(DISTINCT CUSTOMERS) `Количество получателей`
	from dwh_prod.sales_transactions SALES
	join dwh_prod.product_reference_view MEDS 
		ON SALES.MEDS = MEDS.MEDS
	WHERE DTYPE = 6051
	AND SALES_SUBSPECIES in SUBSPECIES
	AND SALES.DDATE 
        BETWEEN START_PREV_DATE and END_PREV_DATE
	group by 1,2
),

DOC_24 as 
(
	select 					         
			MEDS.SIMILARS_CODE as `Симилар`,
			MEDS.CONCERN_NAME  as `Концерн`,
			count(DISTINCT DOC) `Документы с продуктом`,
			COUNT(DISTINCT PAYER) `Количество клиентов`,
			count(DISTINCT CUSTOMERS) `Количество получателей`
	from dwh_prod.sales_transactions SALES
	join dwh_prod.product_reference_view MEDS 
		ON SALES.MEDS = MEDS.MEDS
	WHERE DTYPE = 6051
	AND SALES_SUBSPECIES in SUBSPECIES
	AND SALES.DDATE 
        BETWEEN START_CURR_DATE and END_CURR_DATE
	group by 1,2
)

select 		   
	if(YEAR_24.`Симилар` is null,
       YR_23.`Симилар`,
       YEAR_24.`Симилар`) as `Симилар`,

	if(YEAR_24.`Наименование` is null,
       YR_23.`Наименование`,
       YEAR_24.`Наименование`) as `Наименование`,

	if(YEAR_24.`Производитель` is null,
       YR_23.`Производитель`,
       YEAR_24.`Производитель`) as `Производитель`,

	if(YEAR_24.`Концерн` is null,
       YR_23.`Концерн`,
       YEAR_24.`Концерн`) as `Концерн`,

	DOSE       as `Фасовка`,
	FORM_NAME  as `Форма выпуска`,

	YR_23.`Цена продажи 1 уп`
        as `Цена продажи 1 уп 23`,
	YEAR_24.`Цена продажи 1 уп`
        as `Цена продажи 1 уп 24`,

	YR_23.`Себестоимость 1 уп`
        as `Себестоимость 1 уп 23`,
	YEAR_24.`Себестоимость 1 уп`
        as `Себестоимость 1 уп 24`,

	YR_23.`Валовый доход 1 уп`
        as `Валовый доход 1 уп 23`,
	YEAR_24.`Валовый доход 1 уп`
        as `Валовый доход 1 уп 24`,

	row_number() over(
        order by `Сумма продажи с НДС 23г` desc
    ) as `Рейтинг продаж 23`,

	row_number() over(
        order by `Сумма продажи с НДС 24г` desc
    ) as `Рейтинг продаж 24`,

	(`Сумма продажи с НДС 24г`
        / NULLIF(`Сумма продажи с НДС 23г`,0)) - 1
        as `Динамика продаж`,

	YR_23.`Кол-во продано`
        as `Кол-во продано 23`,
	YEAR_24.`Кол-во продано`
        as `Кол-во продано 24`,

	round(
        `Кол-во продано 24`
        / NULLIF(`Кол-во продано 23`,0)
    ,2) as `Динамика объёма`,

	DOC_23.`Документы с продуктом`
        as `Документы 23`,
	DOC_24.`Документы с продуктом`
        as `Документы 24`,

	DOC_23.`Количество клиентов`
        as `Клиенты 23`,
	DOC_24.`Количество клиентов`
        as `Клиенты 24`,

	DOC_23.`Количество получателей`
        as `Получатели 23`,
	DOC_24.`Количество получателей`
        as `Получатели 24`

from YEAR_24

FULL JOIN YEAR_23 as YR_23
	ON YR_23.`Симилар` = YEAR_24.`Симилар`
	and YR_23.`Концерн` = YEAR_24.`Концерн`

LEFT JOIN DOC_24
	ON DOC_24.`Симилар` = YEAR_24.`Симилар`
	and DOC_24.`Концерн` = YEAR_24.`Концерн`

LEFT JOIN DOC_23
	ON DOC_23.`Симилар` = YR_23.`Симилар`
	and DOC_23.`Концерн` = YR_23.`Концерн`

LEFT ANY JOIN dwh_prod.product_dictionary bm
	ON bm.SIMILARS_CODE = DOC_23.`Симилар`

where `Симилар` is not null
'''

# Скользящие дни. Функция возвращает первое число текущ мес, сегодняшнее число - 1 день, первое число того же месяца но год назад и сегодн число - 1 день но год назад
def rolling_dates(today):

    if today.day == 1:
        return

    # Первое число текущего месяца
    start_curr = today.replace(day=1)
    # По вчерашнее число текущего месяца
    end_curr = today - timedelta(days=1)

    # Получаем первое число текущего месяца предыдущего года
    start_prev = today.replace(year=today.year - 1, day=1)

    end_prev = end_curr.replace(year=end_curr.year - 1)

    # Даты в название столбцов
    start_curr_head_date = f'{start_curr.year}.{start_curr.month}.{start_curr.day}'
    end_curr_head_date = f'{end_curr.year}.{end_curr.month}.{end_curr.day}'
    start_prev_head_date = f'{start_prev.year}.{start_prev.month}.{start_prev.day}'
    end_prev_head_date = f'{end_prev.year}.{end_prev.month}.{end_prev.day}'

    start_curr = start_curr.strftime('%Y-%m-%d')
    end_curr = end_curr.strftime('%Y-%m-%d')
    start_prev = start_prev.strftime('%Y-%m-%d')
    end_prev = end_prev.strftime('%Y-%m-%d')

    return (
        start_curr, end_curr,
        start_prev, end_prev,
        start_curr_head_date, end_curr_head_date,
        start_prev_head_date, end_prev_head_date
    )


def months_dates(today):
    ''' Начало и конец месяца для ежемесячной выгрузки'''

    # Получаем первый день предыдущего месяца
    if today.month == 1:
        start_prev_month = today.replace(year=today.year - 1, month=12, day=1)
    else:
        start_prev_month = today.replace(month=today.month - 1, day=1)

     # Для всех остальных месяцев просто получаем последний день
    _, last_day_prev_month = calendar.monthrange(start_prev_month.year, start_prev_month.month)
    end_prev_month = start_prev_month.replace(day=last_day_prev_month)

    # Проверяем, является ли предыдущий год високосным TRUE or FALSE
    is_past_year_leap = calendar.isleap(today.year - 1)

    # Получаем даты за предыдущий год
    start_past_year = start_prev_month.replace(year=start_prev_month.year - 1)
    end_past_year = end_prev_month.replace(year=end_prev_month.year - 1)

    # Если предыдущий месяц — февраль и текущий год високосный, то в прошлом году февраль будет 28 дней
    if start_prev_month.month == 2:
        # Если в предыдущем месяце текущего года было 28 дней,
        # и прошлый год был високосным, то в прошлом году февраль будет 29 дней
        if last_day_prev_month == 28 and is_past_year_leap:
            end_past_year = end_past_year.replace(day=29)
        # Если в предыдущем месяце текущего года было 29 дней (високосный год),
        # то в прошлом году февраль будет 28 дней
        elif last_day_prev_month == 29:
            end_past_year = end_past_year.replace(day=28)
        else:
            end_past_year = end_past_year.replace(day=28)

    # Даты в название столбцов
    start_head_month = f'{start_prev_month.year}.{start_prev_month.month}'
    end_head_month = f'{start_past_year.year}.{start_past_year.month}'

    # Преобразуем в строки
    start_prev_month = start_prev_month.strftime('%Y-%m-%d')
    end_prev_month = end_prev_month.strftime('%Y-%m-%d')
    start_past_month = start_past_year.strftime('%Y-%m-%d')
    end_past_month = end_past_year.strftime('%Y-%m-%d')

    return (
        start_prev_month, end_prev_month,
        start_past_month, end_past_month,
        start_head_month, end_head_month
    )


def quarter_dates(today):

    # Текущий квартал
    current_quarter = (today.month - 1) // 3 + 1

    # Начало предыдущего(свежего) квартала
    if current_quarter == 1:
        # Если текущий квартал первый, предыдущий это четвертый квартал прошлого года
        start_previous_quarter = datetime(today.year - 1, 10, 1)
    else:
        # Иначе просто отнимаем 1 от текущего квартала
        start_previous_quarter = datetime(today.year, 3 * (current_quarter - 2) + 1, 1)

    # Конец предыдущего квартала
    if current_quarter == 1:
        end_previous_quarter = datetime(today.year - 1, 12, 31)
    else:
        # Для получения последнего числа пред квартала. Вычтем из 1 числа текущего месяца один день.
        end_previous_quarter = (datetime(today.year, 3 * (current_quarter - 1) + 1, 1) - timedelta(days=1))

    # Получаем даты начала и конца квартала прошлого года
    start_past_quarter = start_previous_quarter.replace(year=start_previous_quarter.year - 1)
    end_past_quarter = end_previous_quarter.replace(year=end_previous_quarter.year - 1)

    # В названии столбцов будет такой формат для квартала например '2020-Q2'
    number_of_quarter = (start_previous_quarter.month - 1) // 3 + 1
    prev_head_quart = f'{start_previous_quarter.year}-Q{number_of_quarter}'
    past_head_quart = f'{start_past_quarter.year}-Q{number_of_quarter}'

    # Преобразуем в строки
    start_prev_quarter = start_previous_quarter.strftime('%Y-%m-%d')
    end_prev_quarter = end_previous_quarter.strftime('%Y-%m-%d')
    start_past_quarter = start_past_quarter.strftime('%Y-%m-%d')
    end_past_quarter = end_past_quarter.strftime('%Y-%m-%d')

    return (
        start_prev_quarter, end_prev_quarter,
        start_past_quarter, end_past_quarter,
        prev_head_quart, past_head_quart
    )


def halfyears_dates(today):
    '''Возвращает даты 1 и 2 полугодия'''

    if datetime.today().month > 6: # В июле выгружаем 1-й квартал
        start_curr_hlr = datetime(today.year, 1, 1)
        end_curr_hlr = datetime(today.year, 6, 30)

        start_past_hlr = datetime(today.year - 1, 1, 1)
        end_past_hlr = datetime(today.year - 1, 6, 30)

        curr_head_hlr = f'1 пг {today.year}'
        past_head_hlr = f'1 пг {today.year - 1}'

    else:
        start_curr_hlr = datetime(today.year - 1, 7, 1)
        end_curr_hlr = datetime(today.year - 1, 12, 31)

        start_past_hlr = datetime(today.year - 2, 7, 1)
        end_past_hlr = datetime(today.year - 2, 12, 31)

        curr_head_hlr = f'2 пг {today.year - 1}'
        past_head_hlr = f'2 пг {today.year - 2}'

    return (
        start_curr_hlr.strftime('%Y-%m-%d'),
        end_curr_hlr.strftime('%Y-%m-%d'),
        start_past_hlr.strftime('%Y-%m-%d'),
        end_past_hlr.strftime('%Y-%m-%d'),
        curr_head_hlr,
        past_head_hlr
    )

def year_dates(today):
    """Возвращает даты за предыдущий год."""

    start_previous_year = datetime(today.year - 1, 1, 1).strftime('%Y-%m-%d')
    end_previous_year = datetime(today.year - 1, 12, 31).strftime('%Y-%m-%d')
    start_two_years_ago = datetime(today.year - 2, 1, 1).strftime('%Y-%m-%d')
    end_two_years_ago = datetime(today.year - 2, 12, 31).strftime('%Y-%m-%d')

    # В названии столбцов будет такой формат года например '21г'
    prev_head_year = f'{start_previous_year[2:4]}г.'
    past_head_year = f'{start_two_years_ago[2:4]}г.'

    return (
        start_previous_year, end_previous_year,
        start_two_years_ago, end_two_years_ago,
        prev_head_year, past_head_year
    )

'''Здесь меняем стиль в файле excel (цвета шапки, шрифты, отступы и тд)'''
def edit_excel_file(file_path):

    xl_file = load_workbook(file_path)

    xl_active = xl_file.active

    header_fill = PatternFill(start_color="B8F782", end_color="B8F782", fill_type="solid")
    for cell in xl_active[1]:
        cell.fill = header_fill
        # Установка переноса текста для шапки
        cell.alignment = Alignment(wrap_text=True)

    # Автоматическое увеличение ширины столбцов
    for cell in xl_active[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Устанавливаем фиксированную ширину столбцов (19 символов)
    for col in xl_active.columns:
        column_letter = col[0].column_letter
        xl_active.column_dimensions[column_letter].width = 19

    # Отсупаем три строки сверху (вставляем 3 пустые)
    xl_active.insert_rows(1, 3)

    # Добавляем подпись в ячейку и центрируем ее
    info_cell = xl_active['A1']
    info_cell.value = 'В выгрузке не учитываются возвраты, только проданные упаковки'
    info_cell.font = Font(bold=True, italic=True)
    info_cell.alignment = Alignment(horizontal='left', vertical='center')

    # Автоматический фильтр добавляем с 4 строки
    last_column = get_column_letter(xl_active.max_column)
    xl_active.auto_filter.ref = f"A4:{last_column}{xl_active.max_row}"

    # Сохраняем изменения в файл
    xl_file.save(file_path)
    print(f'Файл {file_path} успешно отредактирован.')


def execute_and_export_data(
        start_current,
        end_current,
        start_previous,
        end_previous,
        curr_date_head,
        past_date_head,
        file_path,
        report_type='daily'   # Далее здесь будем передавать monthly, quarterly, yearly
    ):

    client = Client(
            host='HOST',
            user='USS',
            password='PASS',
        )

    """
     Генерация отчетов с разными фильтрами 
     Для monthly, quarterly, yearly создается 4 файла.
     Для daily создается 1 файл с общим фильтром.
    """

    subspecies_filters = {
        'TOTAL':
            "'channel_region_a', "
            "'channel_region_b', "
            "'channel_distributors'",

        'REGION_A':
            "'channel_region_a'",

        'REGION_B':
            "'channel_region_b'",

        'DISTRIBUTION':
            "'channel_distributors'"
    }

    # Преобразуем дату в формате строк в объекты date
    start_current_date = datetime.strptime(start_current, '%Y-%m-%d').date()
    end_current_date = datetime.strptime(end_current, '%Y-%m-%d').date()


    if report_type == 'yearly': # Ежегодн выгрузка
        file_path = os.path.join(file_path, 'Ежегодный')
        file_name_pred = f'Год_{end_current_date.year}'
    elif report_type == 'quarterly': # Ежеквартальная
        file_path = os.path.join(file_path, 'Квартальный')
        quarter = (end_current_date.month - 1) // 3 + 1
        file_name_pred = f'Квартал_{end_current_date.year}-Q{quarter}'
    elif report_type == 'halfyear':  # Ежеквартальная
        file_path = os.path.join(file_path, 'Полугодовой')
        if datetime.today().month > 6:
            halfyear = 1
            file_name_pred = f'Полугодие_{halfyear}_{datetime.today().year}'
        else:
            halfyear = 2
            file_name_pred = f'Полугодие_{halfyear}_{datetime.today().year - 1}'
    elif report_type == 'monthly': # Ежемесячная
        file_path = os.path.join(file_path, 'Ежемесячный')
        month = end_current_date.month
        file_name_pred = f'Месяц_{end_current_date.year}-M{month}'
    else: # daily
        file_path = os.path.join(file_path, 'Ежедневный')
        file_name_pred = f'Скользящ_мес_{end_current}'
        # Везде нам нужны 4 выгрузки с 3 каналами + общий, но для ежедневного только общий, поэтому присваиваем словарю новую переменную со всеми каналами

    # В соответствии с типом отчета формируем датафреймы, записываем их в файлы и редактируем стиль в екселе.
    for key, subspecies in subspecies_filters.items():
        file_name_full = f'{file_name_pred}_{key}.xlsx'
        full_path = os.path.join(file_path, file_name_full)
        # Выполняем запросы в соответствии с типом отчета и сохраняем данные в файл
        query = Q_CATEGORY_REPORT.format(
            start_curr_date=start_current,
            end_curr_date=end_current,
            start_prev_date=start_previous,
            end_prev_date=end_previous,
            subspecies=subspecies
        )

        column_names = [
            "Симилар", "Наименование", "Производитель", "Концерн", "Бренд", "Ассортимент ТД",
            "Ассортимент ЦФО", "Ассортимент ЮФО", "Ассортимент стороннего закупа",
            "ТГ (Товарная группа)", "ТК (Товарная категория)", "ПК (Товарная подкатегория)",
            "МНН", "Признак ЖВ", "Регистрация", "Норма отпуска", "СТМ/УСТМ", "ВМТ",
            "Закрепленный ассортимент ИРИС", "Группа ЦО", "Фасовка", "Форма выпуска",
            f"ЦГР Цена Продажи {past_date_head}",
            f"ЦГР Цена Продажи {curr_date_head}",
            f"Себестоимость 1 уп руб с НДС {past_date_head}",
            f"Себестоимость 1 уп руб с НДС {curr_date_head}",
            f"Цена продажи 1 уп руб с НДС {past_date_head}",
            f"Цена продажи 1 уп руб с НДС {curr_date_head}",
            f"Валовый доход 1 уп руб без НДС {past_date_head}",
            f"Валовый доход 1 уп руб без НДС {curr_date_head}",
            f"Гросс-маржа.1 уп руб без НДС {past_date_head}",
            f"Гросс-маржа.1 уп руб без НДС {curr_date_head}",
            f"Сумма покупки с НДС с КСП {past_date_head}",
            f"Сумма покупки с НДС с КСП {curr_date_head}",
            f"Сумма покупки без НДС с КСП {past_date_head}",
            f"Сумма покупки без НДС с КСП {curr_date_head}",
            f"Сумма покупки без НДС без КСП (бухг.) {past_date_head}",
            f"Сумма покупки без НДС без КСП (бухг.) {curr_date_head}",
            f"Сумма КСП {past_date_head}",
            f"Сумма КСП {curr_date_head}",
            f"Сумма КСП бонус {past_date_head}",
            f"Сумма КСП бонус {curr_date_head}",
            f"Maркетинг без НДС {past_date_head}",
            f"Maркетинг без НДС {curr_date_head}",
            f"Сумма продажи с НДС {past_date_head}",
            f"Сумма продажи с НДС {curr_date_head}",
            f"Сумма продажи без НДС {past_date_head}",
            f"Сумма продажи без НДС {curr_date_head}",
            f"Доля канала ЮФО в продажах {past_date_head}",
            f"Доля канала ЦФО в продажах {past_date_head}",
            f"Доля канала Дистрибуция в продажах {past_date_head}",
            f"Доля канала ЮФО в продажах {curr_date_head}",
            f"Доля канала ЦФО в продажах {curr_date_head}",
            f"Доля канала Дистрибуция в продажах {curr_date_head}",
            f"Рейтинг Суммы продажи с НДС {past_date_head}",
            f"Рейтинг Суммы продажи с НДС {curr_date_head}",
            f"Рейтинг рынок ДСМ {past_date_head} по Сумме продажи",
            f"Рейтинг рынок ДСМ {curr_date_head} по Сумме продажи",
            f"Динамика Суммы продажи с НДС {curr_date_head}/{past_date_head}",
            f"Валовый доход без НДС {past_date_head}",
            f"Валовый доход без НДС {curr_date_head}",
            f"Рейтинг Валовый доход {past_date_head}",
            f"Рейтинг Валовый доход {curr_date_head}",
            f"Динамика Валовый доход {curr_date_head}/{past_date_head}",
            f"Кол-во продано, шт {past_date_head}",
            f"Кол-во продано, шт {curr_date_head}",
            f"Рейтинг Кол-во продано {past_date_head}",
            f"Рейтинг рынок ДСМ {past_date_head} кол-во закупки,шт",
            f"Рейтинг Кол-во продано {curr_date_head}",
            f"Рейтинг рынок ДСМ {curr_date_head} кол-во закупки,шт",
            f"Динамика Кол-во продано {curr_date_head}/{past_date_head}",
            f"Наценки в продажах {past_date_head}",
            f"Наценки в продажах {curr_date_head}",
            f"Фарм СМ — Москва {curr_date_head}",
            f"Фарм СМ — Краснодар {curr_date_head}",
            f"Кол-во документов с симиларом {past_date_head}",
            f"Кол-во документов с симиларом {curr_date_head}",
            f"Количество грузополучатетелей {past_date_head}",
            f"Количество грузополучатетелей {curr_date_head}",
            f"Количество клиентов {past_date_head}",
            f"Количество клиентов {curr_date_head}",
            f"Кол-во симиларов из ТГ в документах {past_date_head}",
            f"Кол-во симиларов из ТГ в документах {curr_date_head}",
            f"Кол-во симиларов из ТК в документах {past_date_head}",
            f"Кол-во симиларов из ТК в документах {curr_date_head}",
            f"Кол-во симиларов из ТПК в документах {past_date_head}",
            f"Кол-во симиларов из ТПК в документах {curr_date_head}",
            f"Пенетрация в ТГ {past_date_head}",
            f"Пенетрация в ТК {past_date_head}",
            f"Пенетрация в ТПК {past_date_head}",
            f"Пенетрация в МНН {past_date_head}",
            f"Пенетрация в ТГ {curr_date_head}",
            f"Пенетрация в ТК {curr_date_head}",
            f"Пенетрация в ТПК {curr_date_head}",
            f"Пенетрация в МНН {curr_date_head}"
        ]

        # Получаем данные из запроса и выгружаем в датафрейм
        #data_frame = client.query_dataframe(query)
        query_result = client.execute(query)

        data_frame_pd = pd.DataFrame(query_result, columns=column_names)

        # Список столбцов, которые нужно выбрать и преобразовать в числовые данные (сейчас там часть строковых данных)
        columns_to_select = [
            "Product Group", "Наименование", "Производитель",
            "Концерн", "Бренд", "Ассортимент Retail",

            "Ассортимент Region A",
            "Ассортимент Region B",
            "Ассортимент стороннего закупа",

            "ТГ (Товарная группа)",
            "ТК (Товарная категория)",
            "ПК (Товарная подкатегория)",

            "МНН", "Признак ЖВ", "Регистрация",
            "Норма отпуска", "СТМ/УСТМ", "ВМТ",

            "Закрепленный ассортимент",
            "Группа ЦО",
            "Фасовка",
            "Форма выпуска",

            f"Price Segment {past_date_head}",
            f"Price Segment {curr_date_head}",

            f"Cost per Unit VAT {past_date_head}",
            f"Cost per Unit VAT {curr_date_head}",

            f"Selling Price VAT {past_date_head}",
            f"Selling Price VAT {curr_date_head}",

            f"Gross Profit per Unit {past_date_head}",
            f"Gross Profit per Unit {curr_date_head}",

            f"Gross Margin per Unit {past_date_head}",
            f"Gross Margin per Unit {curr_date_head}",

            f"Purchase Amount VAT {past_date_head}",
            f"Purchase Amount VAT {curr_date_head}",

            f"Purchase Amount no VAT {past_date_head}",
            f"Purchase Amount no VAT {curr_date_head}",

            f"Purchase Amount Accounting {past_date_head}",
            f"Purchase Amount Accounting {curr_date_head}",

            f"Bonus Amount {past_date_head}",
            f"Bonus Amount {curr_date_head}",

            f"Bonus Amount Extra {past_date_head}",
            f"Bonus Amount Extra {curr_date_head}",

            f"Marketing Support {past_date_head}",
            f"Marketing Support {curr_date_head}",

            f"Sales Amount VAT {past_date_head}",
            f"Sales Amount VAT {curr_date_head}",

            f"Sales Amount no VAT {past_date_head}",
            f"Sales Amount no VAT {curr_date_head}",

            f"Channel Share Region B {past_date_head}",
            f"Channel Share Region A {past_date_head}",
            f"Channel Share Distribution {past_date_head}",

            f"Channel Share Region B {curr_date_head}",
            f"Channel Share Region A {curr_date_head}",
            f"Channel Share Distribution {curr_date_head}",

            f"Sales Rank {past_date_head}",
            f"Sales Rank {curr_date_head}",

            f"Market Audit Rank {past_date_head}",
            f"Market Audit Rank {curr_date_head}",

            f"Sales Dynamics {curr_date_head}/{past_date_head}",

            f"Gross Profit {past_date_head}",
            f"Gross Profit {curr_date_head}",

            f"Gross Profit Rank {past_date_head}",
            f"Gross Profit Rank {curr_date_head}",

            f"Gross Profit Dynamics {curr_date_head}/{past_date_head}",

            f"Units Sold {past_date_head}",
            f"Units Sold {curr_date_head}",

            f"Units Sold Rank {past_date_head}",
            f"Market Volume Rank {past_date_head}",

            f"Units Sold Rank {curr_date_head}",
            f"Market Volume Rank {curr_date_head}",

            f"Units Sold Dynamics {curr_date_head}/{past_date_head}",

            f"Margin % {past_date_head}",
            f"Margin % {curr_date_head}",

            f"Supplier Avg Price Region 1 {curr_date_head}",
            f"Supplier Avg Price Region 2 {curr_date_head}",

            f"Documents with Product {past_date_head}",
            f"Documents with Product {curr_date_head}",

            f"Receivers {past_date_head}",
            f"Receivers {curr_date_head}",

            f"Clients {past_date_head}",
            f"Clients {curr_date_head}",

            f"TG Products in Docs {past_date_head}",
            f"TG Products in Docs {curr_date_head}",

            f"TC Products in Docs {past_date_head}",
            f"TC Products in Docs {curr_date_head}",

            f"TSC Products in Docs {past_date_head}",
            f"TSC Products in Docs {curr_date_head}",

            f"Penetration TG {past_date_head}",
            f"Penetration TC {past_date_head}",
            f"Penetration TSC {past_date_head}",
            f"Penetration MNN {past_date_head}",

            f"Penetration TG {curr_date_head}",
            f"Penetration TC {curr_date_head}",
            f"Penetration TSC {curr_date_head}",
            f"Penetration MNN {curr_date_head}",
        ]

        for col in columns_to_select:
            data_frame_pd[col] = pd.to_numeric(data_frame_pd[col], errors='coerce').fillna(0).astype('float64')

        # Преобразуем все столбцы в float64
        for col in columns_to_select:
            data_frame_pd[col] = pd.to_numeric(data_frame_pd[col], errors='coerce')

        data_frame_pd.to_excel(full_path, index=False)
        edit_excel_file(full_path)
        print(f'Файл {full_path} успешно создан и отредактирован.')


def _generate_report(file_path, report_type, date_check_func=None):
    """
    Общая функция для генерации отчетов
     file_path: путь для сохранения
     report_type: тип отчета ('daily', 'monthly', 'quarterly', 'yearly')
     date_check_func: функция для проверки даты (опционально)
    """
    today = datetime.today()
    #today = datetime.strptime('2025-04-04', '%Y-%m-%d').date()

    # Проверяем если функция = None, тогда выполняем все отчеты. И если условие today = today УКАЗАННОЕ в функции не выполняется - тогда пропускаем генерацию этого отчета
    if date_check_func and not date_check_func(today):
        return

    print(f'Начинается генерация {report_type} отчета')

    # Получаем даты в зависимости от типа отчета
    if report_type == 'daily':
        dates = rolling_dates(today)
        curr_head = f'{dates[4]}-{dates[5]}'
        past_head = f'{dates[6]}-{dates[7]}'
    elif report_type == 'monthly':
        dates = months_dates(today)
        curr_head, past_head = dates[4], dates[5]
    elif report_type == 'quarterly':
        dates = quarter_dates(today)
        curr_head, past_head = dates[4], dates[5]
    elif report_type == 'yearly':
        dates = year_dates(today)
        curr_head, past_head = dates[4], dates[5]
    elif report_type == 'halfyear':
        dates = halfyears_dates(today)
        curr_head, past_head = dates[4], dates[5]
    else:
        raise ValueError(f"Unknown report type: {report_type}")

    # Вызываем основную функцию экспорта
    execute_and_export_data(
        dates[0], dates[1],  # start_current, end_current
        dates[2], dates[3],  # start_previous, end_previous
        curr_head, past_head,
        file_path,
        report_type=report_type
    )

def generate_daily_report(file_path):
    """Генерация дневного отчета (не выполняется 1 числа)"""
    _generate_report(
        file_path,
        report_type= 'daily',
        date_check_func=lambda today: today.day != 1
    )

def generate_monthly_report(file_path):
    """Генерация месячного отчета (только 10 числа)"""
    _generate_report(
        file_path,
        report_type= 'monthly',
        date_check_func=lambda today: today.day == 10
    )

def generate_quarterly_report(file_path):
    """Генерация квартального отчета (10 числа начала квартала)"""
    _generate_report(
        file_path,
        report_type= 'quarterly',
        date_check_func=lambda today: today.day == 10 and (today.month - 1) % 3 == 0
    )

def generate_yearly_report(file_path):
    """Генерация годового отчета (только 15 февраля)"""
    _generate_report(
        file_path,
        report_type='yearly',
        date_check_func=lambda today: today.month == 2 and today.day == 15
    )

#--------------ДОРАБОТКА ПОЛУГОДИЕ-----------------
def generate_halfyear_report(file_path):
    """Генерация полугодового отчета (20 июля и 28 января)"""
    _generate_report(
         file_path,
         report_type='halfyear',
         date_check_func=lambda today: (today.month == 7 and today.day == 20) or (today.month == 1 and today.day == 28)
    )

if os.name == 'nt':
    path_file = r'\airflow_files\Маркетинг'

    generate_daily_report(path_file)

    generate_monthly_report(path_file)

    generate_quarterly_report(path_file)

    generate_yearly_report(path_file)

    generate_halfyear_report(path_file)

else:
    from airflow import DAG
    from airflow.providers.standard.operators.python import PythonOperator

    DAG_ID = 'CREATE_MARKETING_FILES'
    MAIL_RECIPIENT = ['@pop.ru']
    base_path = '/airflow_files/Маркетинг'

    with DAG(
            DAG_ID,
            default_args={
                'owner': 'Vasilchenko_N',
                'email': MAIL_RECIPIENT,
                'email_on_failure': True,
                'email_on_retry': False,
                'retries': 2,
                'retry_delay': timedelta(minutes=5),
            },
            description='DAG для формирования 4 типов отчетов для маркетинга (ежедневный, мес, кварт, ежегодн)',
            schedule_interval='0 8 * * *',  # Выполнение DAG-а ежедневно в 11:00 по MSC
            start_date=datetime(2025, 3, 18),
            catchup=False,
            tags=['MARKETING', 'UPLOAD', 'FILE', '..OPT'],
            access_control={
                'opt_role': {'can_read', 'can_edit', 'can_delete'}
            },
    ) as dag:

        daily_task = PythonOperator(
            task_id='ежедневная_скользящая_выгрузка_отчета',
            python_callable=generate_daily_report,
            op_kwargs={'file_path': base_path},
        )

        monthly_task = PythonOperator(
            task_id='ежемесячная_выгрузка_отчета',
            python_callable=generate_monthly_report,
            op_kwargs={'file_path': base_path},
        )

        quarterly_task = PythonOperator(
            task_id='ежеквартальная_выгрузка_отчета',
            python_callable=generate_quarterly_report,
            op_kwargs={'file_path': base_path},
        )

        halfyear_task = PythonOperator(
            task_id='полугодовая_выгрузка',
            python_callable=generate_halfyear_report,
            op_kwargs={'file_path': base_path},
        )

        yearly_task = PythonOperator(
            task_id='ежегодная_выгрузка_отчета_15_февраля',
            python_callable=generate_yearly_report,
            op_kwargs={'file_path': base_path},
        )

        # Поочередно запускаем и проверяем условия
        daily_task >> monthly_task >> quarterly_task >> halfyear_task >> yearly_task







