import re
import os
import shutil
import datetime
from typing import Union

import pandas as pd
from clickhouse_driver import Client
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.table import TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

GET_DATA_QUERY = '''
WITH
/*
Формируем таблицу с остатками
*/
RESTS AS (
    SELECT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        /* Сумма остатка в шт. на сегодняшний день - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_TOTAL_TODAY,
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_TOTAL_TODAY_CFO,
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_TOTAL_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_TOTAL_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_TOTAL_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_TOTAL_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - Сантенс (только ЦФО) */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.STORAGE = 35
        ) AS SUM_AMOUNT_SANTENS_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - Сантенс (только ЦФО) */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.STORAGE = 35
        ) AS SUM_NDS_SANTENS_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква О - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_6_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква О - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_6_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква О - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_6_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква О - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_6_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква О - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_6_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква О - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_6_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Ц - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_11_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква Ц - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_11_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Ц - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_11_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Ц - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_11_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква Ц - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_11_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Ц - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_11_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква М - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_13_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква М - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_13_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква М - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_13_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква М - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_13_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква М - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_13_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква М - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_13_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Л - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_29_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква Л - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_29_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Л - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_29_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Л - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_29_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква Л - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_29_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Л - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_29_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Д - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_32_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква Д - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_32_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Д - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_32_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Д - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_32_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква Д - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_32_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Д - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_32_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Й - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_38_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква Й - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_38_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Й - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_38_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Й - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_38_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква Й - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_38_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Й - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_38_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква И - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_44_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква И - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_44_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква И - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_44_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква И - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_44_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква И - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_44_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква И - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_44_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Y - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_70_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква Y - ЦФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_70_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Y - ЮФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_70_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Y - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_70_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква Y - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_70_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Y - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_70_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква I - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_72_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква I - ЦФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_72_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква I - ЮФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_72_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква I - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_72_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква I - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_72_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква I - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_72_TODAY_UFO,
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_76_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква Щ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_76_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Щ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_76_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Щ - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_76_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буква Щ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_76_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Щ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_76_TODAY_UFO,
        /* ГРУППЫ БУКВ */
        /* Сумма остатка в шт. на сегодняшний день - буквы (А, З, Е) - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_7_25_27_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буквы (А, З, Е) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_7_25_27_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буквы (А, З, Е) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_7_25_27_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (А, З, Е) - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_7_25_27_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буквы (А, З, Е) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_7_25_27_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (А, З, Е) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_7_25_27_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - общий */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT_GROUPS_26_31_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_26_31_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_26_31_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - общий */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_NDS_GROUPS_26_31_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_26_31_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_26_31_TODAY_UFO
    /* Формируем таблицу с ценами из накладных (строки документов) */
    FROM (
        SELECT
            LST,
            PRICE1
        FROM opt_prod.BI_LST
    ) AS LST
    /* Выбираем остатки и сроки хранения */
    INNER JOIN (
        SELECT
            MEDS,
            LST,
            AMOUNT,
            STORAGE,
            GOODS_GROUPS,
            if(STORAGE IN (36, 39), 'ЮФО', 'ЦФО') AS DISTRICT
        FROM opt_prod.BI_RESTS
        WHERE
            TRUNC_ONDATE = toDate('{date}')
            AND AMOUNT > 0
            /*
            ЦФО:
            15 - ООО "Здравсервис"
            ЮФО:
            26 - ООО "Здравсервис Юг"
            126 - ОП ООО Здравсервис(Краснодар)
            */
            AND DEPTS IN (15, 26, 126)
            /*
            ЦФО:
            31 - Медикаменты (РТ)
            35 - Сантэнс (Отв. хранение)
            ЮФО:
            36 - Медикаменты Краснодар
            39 - Ставрополь (ЮФО новый склад)
            */
            AND STORAGE IN (31, 35, 36, 39)
            /*
            6 - О (Общие, для всех)
            7 - А (Только для аптек)
            11 - Ц (Товар ВМТ)
            13 - М (Маркетинг)
            25 - З (Закупка под отв-ть Розницы)
            26 - Я (СТМ для коммерции)
            27 - Е (Товар под E-Commerce Розницы )
            29 - Л (Товар ПрофитМед)
            31 - Ф (Товар для ИРИС (Озон, WB))
            32 - Д (Товар для дистрибьюции)
            38 - Й (Предоплатный товар)
            44 - И (Дефицитный товар)
            70 - Y (Товар под двойной буфер)
            72 - I (Товар для Ирис опт)
            76 - Щ (Товар для распродажи)
            */
            AND GOODS_GROUPS IN (
                6, 7, 11, 13, 25, 26, 27,
                29, 31, 32, 38, 44, 70, 72, 76
            )
    ) AS RESTS ON
        RESTS.LST = LST.LST
    INNER JOIN (
        SELECT
            MEDS,
            SIMILARS_CODE
        FROM opt_prod.BI_MEDS
    ) AS MEDS ON
        MEDS.MEDS = RESTS.MEDS
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу с кол-вом и стоимостью товара,
находящиеся в пути на ЦС или РС. На один день могут
быть несколько перемещений одного симилара
*/
IN_THE_WAY AS (
    SELECT
        SIMILARS_CODE,
        SUM(AMOUNT_CFO) AS AMOUNT_CFO,
        SUM(AMOUNT_UFO) AS AMOUNT_UFO,
        SUM(NDS_KSP_CFO) AS NDS_KSP_CFO,
        SUM(NDS_KSP_UFO) AS NDS_KSP_UFO
    FROM (
        SELECT
            SIMILARS_CODE,
            AMOUNT AS AMOUNT_CFO,
            AMOUNT * PRICE AS NDS_KSP_CFO,
            0 AS AMOUNT_UFO,
            0 AS NDS_KSP_UFO
        FROM
            opt_prod.BI_PRCH_TRANSIT_ZS
        WHERE
            /*
            ТОВАР В ПУТИ СДЕЛАЛ НА МЕСЯЦ С CREATE_DATE. СЕЙЧАС АКТИВНЫЙ ПЕРЕЕЗД С РС на ЦС товара и нужны данные в отчете ЛВЮ
            Товар в пути необходим за 2 недели, поскольку часть товара все еще
            в пути, + некоторые поставки ЛПУ могут висеть годами
            CREATE_DATE как datetime с разным значением часов, поэтому BETWEEN на +1 день
            */
            CREATE_DATE BETWEEN
                date_sub(toDate('{date}'), 30)
                AND date_add(DAY, 1, toDate('{date}'))
            AND IS_BUDGET = 0
        UNION ALL
        SELECT
            SIMILARS_CODE,
            0 AS AMOUNT_CFO,
            0 AS NDS_KSP_CFO,
            AMOUNT AS AMOUNT_UFO,
            AMOUNT * PRICE AS NDS_KSP_UFO
        FROM
            opt_prod.BI_PRCH_TRANSIT_ZSU
        WHERE
            CREATE_DATE BETWEEN
                date_sub(toDate('{date}'), 30)
                AND date_add(DAY, 1, toDate('{date}'))
    ) AS RAW
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу из прайсов поставщиков с кол-вом
поставщиков и кол-вом товаров, которые они могут предоставить
за прошлый рабочий день недели
*/
PRICE AS (
    SELECT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        countIf(
            DISTINCT PRICE.PROVIDERS,
            PROVIDERS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS COUNT_PROVIDERS,
        countIf(
            DISTINCT PRICE.PROVIDERS,
            PROVIDERS.DISTRICT = 'ЦФО'
        ) AS COUNT_PROVIDERS_CFO,
        countIf(
            DISTINCT PRICE.PROVIDERS,
            PROVIDERS.DISTRICT = 'ЮФО'
        ) AS COUNT_PROVIDERS_UFO,
        sumIf(
            PRICE.AMOUNT,
            PROVIDERS.DISTRICT IN ('ЦФО', 'ЮФО')
        ) AS SUM_AMOUNT,
        sumIf(
            PRICE.AMOUNT,
            PROVIDERS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_CFO,
        sumIf(
            PRICE.AMOUNT,
            PROVIDERS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_UFO
    FROM (
        SELECT
            AMOUNT,
            PROVIDERS,
            MEDS
        FROM
            opt_prod.BI_PROVIDERS_PRICE
        WHERE
            PRICE > 0
            AND AMOUNT > 0
            /* Если сегодня понедельник, тогда берем пятницу, иначе - вчерашний день  */
            AND LOAD_DATE = IF(
                toDayOfWeek(toDate('{date}')) = 1,
                today() - 3,
                today() - 1
            )
            AND (
                date_diff(
                    'day',
                    LOAD_DATE,
                    GOOD_TIME
                ) >= 365
                OR GOOD_TIME IS NULL
            )
    ) AS PRICE
    INNER JOIN (
        SELECT
            PROVIDERS,
            /*
            26 - ООО "Здравсервис Юг"
            126 - ОП ООО Здравсервис(Краснодар)
            */
            if(DEPTS IN (26, 126), 'ЮФО', 'ЦФО') AS DISTRICT
        FROM
            opt_prod.BI_PROVIDERS
        WHERE
            /* Убираем "% Торги" (первая буква может отличаться) */
            FULL_NAME NOT LIKE '%орги%'
            /* Убираем все прайсы за исключением ООО "Агроресурсы" - прайс */
            AND (
                FULL_NAME NOT LIKE '%прайс%'
                OR PROVIDERS = '577745'
            )
            AND (
                /* Признак ОУТЗ */
                OUTS_SIGN = 1
                /* 161763 - АО "ЦВ "Протек" (Москва) */
                OR PROVIDERS = 161763
            )
            /* Исключаем поставщика "ЖНВЛС", он является справочным */
            AND PROVIDERS <> 161177
    ) AS PROVIDERS ON
        PROVIDERS.PROVIDERS = PRICE.PROVIDERS
    INNER JOIN opt_prod.BI_MEDS AS MEDS ON
        MEDS.MEDS = PRICE.MEDS
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу о продажах по SALES_SUBSPECIES (ANALYTICAL_ACCOUNT - устаревшее)
в разрезе этого месяца прошлого года (с первого по последнее число),
за последние 60 и 30 дней (не включая указанный день) + для некоторых 90/180/365
*/
SALES AS (
    SELECT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        /* Продажи шт. в прошлом году этого месяца (КП) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR,
        /* Продажи шт. в прошлом году этого месяца (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_CFO,
        /* Продажи шт. в прошлом году этого месяца (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_UFO,
        /* Продажи шт. за последние 60 дней (КП) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS AMOUNT_BUY_BY_KOM_LAST_60_DAYS,
        /* Продажи шт. за последние 60 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_60_DAYS_CFO,
        /* Продажи шт. за последние 60 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_60_DAYS_UFO,
        /* Продажи шт. за последние 30 дней (КП) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS AMOUNT_BUY_BY_KOM_LAST_30_DAYS,
        /* Продажи шт. за последние 30 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_30_DAYS_CFO,
        /* Продажи шт. за последние 30 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_30_DAYS_UFO,
        /* Продажи шт. за последние 7 дней (КП) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS AMOUNT_BUY_BY_KOM_LAST_7_DAYS,
        /* Продажи шт. за последние 7 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_7_DAYS_CFO,
        /* Продажи шт. за последние 7 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_7_DAYS_UFO,
        -----------------------------------------------------------------------
        --------ПРОДАЖ В ШТ С БУКВЫ М КП ОБЩИЕ, ЦФО, ЮФО за 60 дней------------
        -----------------------------------------------------------------------
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_LAST_60_DAYS_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_CFO_LAST_60_DAYS_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_UFO_LAST_60_DAYS_M,
        -------------------------------------------------------------
        --------ПРОДАЖ В ШТ С БУКВЫ М КП ОБЩИЕ, ЦФО, ЮФО за 30 дней------------
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_LAST_30_DAYS_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_CFO_LAST_30_DAYS_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_UFO_LAST_30_DAYS_M,
        -------------------------------------------------------------
        --------ПРОДАЖ В ШТ С БУКВЫ М КП ОБЩИЕ, ЦФО, ЮФО за 7 дней------------
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_LAST_7_DAYS_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_CFO_LAST_7_DAYS_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_KOM_UFO_LAST_7_DAYS_M,
        -----------------------------БЕЗ УЧЕТА М------------------------------------------
        --------ПРОДАЖ В ШТ БЕЗ УЧЕТА БУКВЫ М КП ОБЩИЕ, ЦФО, ЮФО за 60 дней---------------
        ----------------------------------------------------------------------------------
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_LAST_60_DAYS_NO_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_CFO_LAST_60_DAYS_NO_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_UFO_LAST_60_DAYS_NO_M,
        -----------------------------------------------------------------------
        --------ПРОДАЖ В ШТ БЕЗ БУКВЫ М КП ОБЩИЕ, ЦФО, ЮФО за 30 дней------------
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_LAST_30_DAYS_NO_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_CFO_LAST_30_DAYS_NO_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_UFO_LAST_30_DAYS_NO_M,
        ------------------------------------------------------------------------
        --------ПРОДАЖ В ШТ БЕЗ БУКВЫ М КП ОБЩИЕ, ЦФО, ЮФО за 7 дней------------
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_LAST_7_DAYS_NO_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_CFO_LAST_7_DAYS_NO_M,
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_KOM_UFO_LAST_7_DAYS_NO_M,
        -------------------------------------------------------------------------------
        -------------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - общий  */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_CFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_UFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_UFO,
        ---------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБЛЯХ КП ОБЩИЕ, ЦФО, ЮФО с М за 60 дней-----------
        ---------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - общий С БУКВЫ М */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_M,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЦФО С БУКВЫ М*/
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_60_DAYS_M,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЮФО С БУКВЫ М*/
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_60_DAYS_M,
        ---------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБЛЯХ КП ОБЩИЕ, ЦФО, ЮФО с М за 30 дней-----------
        ---------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_M,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_30_DAYS_M,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_30_DAYS_M,
        ---------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБЛЯХ КП ОБЩИЕ, ЦФО, ЮФО с М за 7 дней-----------
        ---------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_M,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_7_DAYS_M,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_7_DAYS_M,
        ---------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБЛЯХ КП ОБЩИЕ, ЦФО, ЮФО БЕЗ УЧЕТА М за 60 дней-----------
        ---------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - общий С БУКВЫ М */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_NO_M,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЦФО С БУКВЫ М*/
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_60_DAYS_NO_M,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЮФО С БУКВЫ М*/
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_60_DAYS_NO_M,
        ---------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБЛЯХ КП ОБЩИЕ, ЦФО, ЮФО БЕЗ УЧЕТА М за 30 дней-----------
        ---------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_NO_M,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_30_DAYS_NO_M,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_30_DAYS_NO_M,
        ---------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБЛЯХ КП ОБЩИЕ, ЦФО, ЮФО БЕЗ УЧЕТА М за 7 дней-----------
        ---------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_NO_M,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_7_DAYS_NO_M,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО'
            )
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_7_DAYS_NO_M,
        -------------------------------------------------------------------------------
        -------------------------------------------------------------------------------
        /* Продажи шт. в прошлом году этого месяца (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_THIS_MONTH_PREV_YEAR_CFO,
        /* Продажи шт. в прошлом году этого месяца (Дистр.) - для ЕД */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_ED_THIS_MONTH_PREV_YEAR_CFO,
        /* Продажи шт. за последние 60 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO,
        /* Продажи шт. за последние 60 дней (Дистр.) - для ЕД */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_ED_LAST_60_DAYS_CFO,
        /* Продажи шт. за последние 30 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO,
        /* Продажи шт. за последние 30 дней (Дистр.) - для ЕД */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_ED_LAST_30_DAYS_CFO,
        /* Продажи шт. за последние 7 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO,
        /* Продажи шт. за последние 7 дней (Дистр.) - для ЕД */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_ED_LAST_7_DAYS_CFO,
        ----------------------------------------------------------------------------
        --------------ПРОДАЖИ В ШТУКАХ ДИСТР с М за 60/30/7 дней-------------------
        ----------------------------------------------------------------------------
        /* Продажи шт. за последние 60 дней (Дистр.) с М */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO_M,
        /* Продажи шт. за последние 30 дней (Дистр.) с М */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO_M,
        /* Продажи шт. за последние 7 дней (Дистр.) с М */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS = 13
        ) AS AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO_M,
        ----------------------------------------------------------------------------
        --------------ПРОДАЖИ В ШТУКАХ ДИСТР БЕЗ УЧЕТА М за 60/30/7 дней-------------------
        ----------------------------------------------------------------------------
        /* Продажи шт. за последние 60 дней (Дистр.) без М */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO_NO_M,
        /* Продажи шт. за последние 30 дней (Дистр.) без М */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO_NO_M,
        /* Продажи шт. за последние 7 дней (Дистр.) без М */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS != 13
        ) AS AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO_NO_M,
        -------------------------------------------------------------------------------
        -------------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_THIS_MONTH_PREV_YEAR_CFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (Дистр.) - для ЕД */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_ED_THIS_MONTH_PREV_YEAR_CFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (Дистр.) - для ЕД */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_ED_LAST_60_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - для ЕД */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_ED_LAST_30_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (Дистр.) - для ЕД */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND CUSTOMERS.IS_ED
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_ED_LAST_7_DAYS_CFO,
        ------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБ ДИСТР с М за 60/30/7 дней-------------------
        ------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 60 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO_M,
        /* Себестоимость с НДС с КСП за последние 30 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO_M,
        /* Себестоимость с НДС с КСП за последние 7 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS = 13
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO_M,
        ------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБ ДИСТР БЕЗ УЧЕТА М за 60/30/7 дней-------------------
        ------------------------------------------------------------------------
        /* Себестоимость с НДС с КСП за последние 60 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO_NO_M,
        /* Себестоимость с НДС с КСП за последние 30 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO_NO_M,
        /* Себестоимость с НДС с КСП за последние 7 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
            AND GOODS_GROUPS != 13
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO_NO_M,
        -------------------------------------------------------------------------------
        -------------------------------------------------------------------------------
        /* Продажи шт. в прошлом году этого месяца (ТД) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR,
        /* Продажи шт. в прошлом году этого месяца (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_CFO,
        /* Продажи шт. в прошлом году этого месяца (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_UFO,
        /* Продажи шт. за последние 60 дней (ТД) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS AMOUNT_BUY_BY_TD_LAST_60_DAYS,
        /* Продажи шт. за последние 60 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_60_DAYS_CFO,
        /* Продажи шт. за последние 60 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_60_DAYS_UFO,
        /* Продажи шт. за последние 30 дней (ТД) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS AMOUNT_BUY_BY_TD_LAST_30_DAYS,
        /* Продажи шт. за последние 30 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_30_DAYS_CFO,
        /* Продажи шт. за последние 30 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_30_DAYS_UFO,
        /* Продажи шт. за последние 7 дней (ТД) - общий */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS AMOUNT_BUY_BY_TD_LAST_7_DAYS,
        /* Продажи шт. за последние 7 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_7_DAYS_CFO,
        /* Продажи шт. за последние 7 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_7_DAYS_UFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_CFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_UFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (ТД) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS,
        /* Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (ТД) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS,
        /* Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (ТД) - общий */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар'
            )
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS,
        /* Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_UFO,
        --------------ПРОДАЖИ В ШТУКАХ Маркетплейсы за 60/30/7 дней-------------------
        /* Продажи шт. за последние 60 дней МП */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.CLIENTS_CATEGORIES = 23
        ) AS AMOUNT_BUY_BY_MP_LAST_60_DAYS,
        /* Продажи шт. за последние 30 дней МП */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
			AND SALES.CLIENTS_CATEGORIES = 23
        ) AS AMOUNT_BUY_BY_MP_LAST_30_DAYS,
        /* Продажи шт. за последние 7 дней МП */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 7, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.CLIENTS_CATEGORIES = 23
        ) AS AMOUNT_BUY_BY_MP_LAST_7_DAYS,
        ---------------------------------------------------------------------------
        --------------ПРОДАЖИ В РУБ Маркетплейсы за 60/30/7 дней-------------------
        /* Себестоимость с НДС с КСП за последние 60 дней (МП) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.CLIENTS_CATEGORIES = 23
        ) AS SUM_BUY_NDS_KSP_BY_MP_LAST_60_DAYS,
        /* Себестоимость с НДС с КСП за последние 30 дней (МП) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.CLIENTS_CATEGORIES = 23
        ) AS SUM_BUY_NDS_KSP_BY_MP_LAST_30_DAYS,
        /* Себестоимость с НДС с КСП за последние 7 дней (МП) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.CLIENTS_CATEGORIES = 23
        ) AS SUM_BUY_NDS_KSP_BY_MP_LAST_7_DAYS
    FROM (
        SELECT
            DDATE AS ONDATE,
            AMOUNT,
            SUM_COST_SNDS,
            MEDS,
            CUSTOMERS,
            SALES_SUBSPECIES,
            GOODS_GROUPS,
            CLIENTS_CATEGORIES
        FROM opt_prod.BI_SALES_NEW
        WHERE
            (
                /*
                Все закомментировано, т.к. теперь нужны все последние 365 дней,
                из-за новых колонок для Ягорь Наталья Михайловна

                Первый и последний месяц указанной даты прошлого года
                ONDATE BETWEEN
                    toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                    AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                OR
                С 60 дней назад указанного дня по указанный день
                ONDATE BETWEEN
                    date_sub(DAY, 60, toDate('{date}'))
                    AND toDate('{date}')
                */
                ONDATE BETWEEN toDate('{date}') - INTERVAL 1 YEAR AND toDate('{date}')
            )
            AND SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар',
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО',
                'Дистрибьюторские продажи',
                'Продажи лог. оператора'
            )
            /* Убираем виртуалки
             * ОБЛФАРМ: согласовано с Добрыниной 2024.07.12
             * АлькорФарм: согласовано с Добрыниной 2024.07.12
             * НЕО-ФАРМ: согласовано с Добрыниной 2024.08.07
             */
            AND CUSTOMERS NOT IN (
                576190,  /* ООО "ОБЛФАРМ" */
                585895,  /* ООО "АлькорФарм" */
                511330,   /* ООО "НЕО-ФАРМ" г.Москва (склад) */
                651677   /* ООО "Ультрафарм" */
            )
            /*
            15 - ООО "Здравсервис"
            26 - ООО "Здравсервис Юг"
            126 - ОП ООО Здравсервис(Краснодар)
            */
            AND DEPTS IN (15, 26, 126)
            /*
            31 - Медикаменты (РТ) / (ФД) / (ТКЗ)
            32 - Медикаменты (ЛПУ)
            34 - Склад ПКУ
            35 - Сантэнс (Отв. хранение)
            36 - Медикаменты Краснодар
            39 - Ставрополь ЮФО новый склад
            */
            AND STORAGE IN (31, 32, 34, 35, 36, 39)
            /* Исключаем возвраты */
            AND DOC NOT IN (
                SELECT DOC FROM opt_prod.BI_DOC
                WHERE DTYPE = 6002
            )
    ) AS SALES
    INNER JOIN (
        SELECT
            CUSTOMERS,
            /* Признак единого дистрибьютора */
            FULL_NAME LIKE '% ЕД%' AS IS_ED
        FROM
            opt_prod.BI_CUSTOMERS
        WHERE
            OWNER_FIRM IS NULL
    ) AS CUSTOMERS ON
        CUSTOMERS.CUSTOMERS = SALES.CUSTOMERS
    INNER JOIN (
        SELECT
            MEDS,
            SIMILARS_CODE
        FROM opt_prod.BI_MEDS
    ) AS MEDS ON
        MEDS.MEDS = SALES.MEDS
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу по заказам из симфони с доп.данными
за прошлый рабочий день недели
*/
PRCH_LISTS AS (
    SELECT
        SIMILARS_CODE,
        COMMENTS_OUTZ,
        SIGN_DEFECTURE,
        if(EXP_DATE_DEFECTURE IS NULL, NULL, EXP_DATE_DEFECTURE::Date) AS EXP_DATE_DEFECTURE
    FROM
        opt_prod.BI_PRCH_LISTS
    WHERE
        /* Если сегодня понедельник, тогда берем пятницу, иначе - вчерашний день  */
        CREATE_DATE = IF(
            toDayOfWeek(toDate('{date}')) = 1,
            today() - 3,
            today() - 1
        )
        AND (
            COMMENTS_OUTZ IS NOT NULL
            OR SIGN_DEFECTURE IS NOT NULL
            OR EXP_DATE_DEFECTURE IS NOT NULL
        )
),
/* Формируем таблицу с буферами */
BUFFERS AS (
    SELECT
        SIMILARS_CODE,
        SUM(BUFFER_CFO) AS SUM_BUFFER_CFO,
        SUM(BUFFER_UFO) AS SUM_BUFFER_UFO
    FROM
        opt_prod.BUFFER_LISTS_TABLE
    WHERE
        DDATE = today()
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу симиларов, которые есть
в предыдущих запросах, с информацией о медсах.
*/
MEDS AS (
    SELECT DISTINCT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        MEDS.MED_NAME AS MED_NAME,
        MEDS_2.IRIS_CODE AS IRIS_CODE,
        MEDS_2.PROVIDER_NAME AS PROVIDER_NAME,
        MEDS.CONCERNS AS CONCERNS,
        MEDS.CONCERN_NAME AS CONCERN_NAME,
        MEDS.VITAL_MED AS VITAL_MED,
        MEDS.MNN AS MNN,
        MEDS.GOODS_GROUP AS GOODS_GROUP,
        MEDS.GOODS_CATEGORY AS GOODS_CATEGORY,
        MEDS.GOODS_SUBCATEGORY AS GOODS_SUBCATEGORY,
        MEDS.VOLUME AS VOLUME,
        MEDS.QUANTITY_PACK AS QUANTITY_PACK,
        MEDS.UNIT_MEASURE AS UNIT_MEASURE,
        MEDS.ABCXYZ AS ABCXYZ,
        MEDS.SEASONALITY AS SEASONALITY,
        if(MEDS.GOODS_TOP = '-', 'Нет', 'Да') AS GOODS_TOP,
        MEDS.STM AS STM,
        if(MEDS.MIX_LOGISTIC, 'Да', 'Нет') AS MIX_LOGISTIC,
        MEDS.FIX_ROZN AS FIX_ROZN,
        MEDS.GOODS_COM_CFO AS GOODS_COM_CFO,
        MEDS.GOODS_COM_UFO AS GOODS_COM_UFO,
        MEDS.CHANNEL_OWNER_CFO AS CHANNEL_OWNER_CFO,
        MEDS.CHANNEL_OWNER_UFO AS CHANNEL_OWNER_UFO,
        If(
            MEDS.GOODS_COM_CFO = 'Да' OR MEDS.GOODS_COM_UFO = 'Да',
            'Да',
            'Нет'
        ) AS GOODS_COM,
        /* Проверяем наличие этого симилара в "Двойном Буфере" */
        if(
            MEDS.SIMILARS_CODE IN (
                SELECT DISTINCT
                    SIMILARS_CODE
                FROM
                    opt_prod.DBL_BUF_SIMILAR_LIST_TABLE
                WHERE
                    toDate(today()) BETWEEN
                        LOAD_DATE AND END_DATE
            ), 'Да', 'Нет'
        ) AS IS_DBL_BUF,
        ifNull(
            CONTRACT.HAS_PRODUCERS_PRICE,
            'Не законтрактованный'
        ) AS CONTRACT
    FROM
        opt_prod.SIMILARS_VIEW AS MEDS
    LEFT JOIN opt_prod.SIMILAR_CONTRACT_TABLE AS CONTRACT ON
        CONTRACT.SIMILARS_CODE = MEDS.SIMILARS_CODE
    LEFT ANY JOIN 
        (
        SELECT
    		SIMILARS_CODE,
    		IRIS_CODE,
    		bp.FULL_NAME AS PROVIDER_NAME
    	FROM
    		opt_prod.BI_MEDS bm
    	LEFT ANY JOIN 
    		opt_prod.BI_PROVIDERS bp ON bp.PROVIDERS = bm.PROVIDERS 
        WHERE
            IRIS_CODE IS NOT NULL
    	GROUP BY
    		1, 2, 3
        ) MEDS_2 ON MEDS.SIMILARS_CODE = MEDS_2.SIMILARS_CODE
    WHERE
        /*
        Выбираем только те симилары, которые были в
        SALES, RESTS, PRCH_LISTS, IN_THE_WAY
        */
        MEDS.SIMILARS_CODE IN (
            SELECT
                SIMILARS_CODE
            FROM (
                SELECT SIMILARS_CODE FROM SALES
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM RESTS
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM PRCH_LISTS
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM IN_THE_WAY
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM PRICE
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM BUFFERS
            )
        )
)
SELECT
    /* Базовая информация о симиларе */
    MEDS.SIMILARS_CODE                                                                AS `SIMILARS_CODE (Код аналога)`,
    MEDS.MED_NAME                                                                     AS `Наименование`,
    MEDS.CONCERNS                                                                     AS `Код концерна`,
    MEDS.CONCERN_NAME                                                                 AS `Концерн`,
    MEDS.IRIS_CODE																	  AS `ИРИС код`,
    MEDS.PROVIDER_NAME                                                                AS `Поставщик`,
    /* Информация о продажах */
    /*
    По просьбе Леонович, от 2024.03.28,
    все продажи меньше нуля установить в 0
    */
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR, 0), 0)              AS `Продажи шт. в прошлом году этого месяца (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_CFO, 0), 0)          AS `Продажи шт. в прошлом году этого месяца (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_UFO, 0), 0)          AS `Продажи шт. в прошлом году этого месяца (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_60_DAYS, 0), 0)                      AS `Продажи шт. за последние 60 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_60_DAYS_CFO, 0), 0)                  AS `Продажи шт. за последние 60 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_60_DAYS_UFO, 0), 0)                  AS `Продажи шт. за последние 60 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_30_DAYS, 0), 0)                      AS `Продажи шт. за последние 30 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_30_DAYS_CFO, 0), 0)                  AS `Продажи шт. за последние 30 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_30_DAYS_UFO, 0), 0)                  AS `Продажи шт. за последние 30 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_7_DAYS, 0), 0)                       AS `Продажи шт. за последние 7 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_7_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 7 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_7_DAYS_UFO, 0), 0)                   AS `Продажи шт. за последние 7 дней (КП) - ЮФО`,
    ---------------------------------------------------------------------------------------------------------------------------------------------------------------
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_60_DAYS_M, 0), 0)                    AS `Продажи шт. с буквы М за последние 60 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_CFO_LAST_60_DAYS_M, 0), 0)                AS `Продажи шт. с буквы М за последние 60 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_UFO_LAST_60_DAYS_M, 0), 0)                AS `Продажи шт. с буквы М за последние 60 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_30_DAYS_M, 0), 0)                    AS `Продажи шт. с буквы М за последние 30 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_CFO_LAST_30_DAYS_M, 0), 0)                AS `Продажи шт. с буквы М за последние 30 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_UFO_LAST_30_DAYS_M, 0), 0)                AS `Продажи шт. с буквы М за последние 30 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_7_DAYS_M, 0), 0)                     AS `Продажи шт. с буквы М за последние 7 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_CFO_LAST_7_DAYS_M, 0), 0)                 AS `Продажи шт. с буквы М за последние 7 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_UFO_LAST_7_DAYS_M, 0), 0)                 AS `Продажи шт. с буквы М за последние 7 дней (КП) - ЮФО`,   
    -----------------------------------------------------------------------------------------------------------------------------------------------
    --------Задач.Добрыниной от 2025-04-10: Добавлены колонки продажи в шт без учета буквы М за 60/30/7 дней по КАНАЛАМ ЦФО, ЮФО и ОБЩИЙ-----------
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_60_DAYS_NO_M, 0), 0)                 AS `Продажи шт. без буквы М за последние 60 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_CFO_LAST_60_DAYS_NO_M, 0), 0)             AS `Продажи шт. без буквы М за последние 60 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_UFO_LAST_60_DAYS_NO_M, 0), 0)             AS `Продажи шт. без буквы М за последние 60 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_30_DAYS_NO_M, 0), 0)                 AS `Продажи шт. без буквы М за последние 30 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_CFO_LAST_30_DAYS_NO_M, 0), 0)             AS `Продажи шт. без буквы М за последние 30 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_UFO_LAST_30_DAYS_NO_M, 0), 0)             AS `Продажи шт. без буквы М за последние 30 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_7_DAYS_NO_M, 0), 0)                  AS `Продажи шт. без буквы М за последние 7 дней (КП) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_CFO_LAST_7_DAYS_NO_M, 0), 0)              AS `Продажи шт. без буквы М за последние 7 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_UFO_LAST_7_DAYS_NO_M, 0), 0)              AS `Продажи шт. без буквы М за последние 7 дней (КП) - ЮФО`,
    -----------------------------------------------------------------------------------------------------------------------------------------------
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR, 0), 0)         AS `Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_CFO, 0), 0)     AS `Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_UFO, 0), 0)     AS `Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 60 дней (КП) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_CFO, 0), 0)             AS `Себестоимость с НДС с КСП за последние 60 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_UFO, 0), 0)             AS `Себестоимость с НДС с КСП за последние 60 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 30 дней (КП) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_CFO, 0), 0)             AS `Себестоимость с НДС с КСП за последние 30 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_UFO, 0), 0)             AS `Себестоимость с НДС с КСП за последние 30 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS, 0), 0)                  AS `Себестоимость с НДС с КСП за последние 7 дней (КП) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 7 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_UFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 7 дней (КП) - ЮФО`,
    ----------------------------------------------------------------------------------------------------------------------------------------------------
    --------Задач.Добрыниной от 2025-04-10: Добавлены колонки продажи в себестоимости с буквы М за 60/30/7 дней по КАНАЛАМ ЦФО, ЮФО и ОБЩИЙ-------------
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_M, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 60 дней (КП) буква М - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_60_DAYS_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 60 дней (КП) буква М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_60_DAYS_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 60 дней (КП) буква М - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_M, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 30 дней (КП) буква М - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_30_DAYS_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 30 дней (КП) буква М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_30_DAYS_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 30 дней (КП) буква М - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_M, 0), 0)                  AS `Себестоимость с НДС с КСП за последние 7 дней (КП) буква М - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_7_DAYS_M, 0), 0)              AS `Себестоимость с НДС с КСП за последние 7 дней (КП) буква М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_7_DAYS_M, 0), 0)              AS `Себестоимость с НДС с КСП за последние 7 дней (КП) буква М - ЮФО`,
    ----------------------------------------------------------------------------------------------------------------------------------------------------
    --------Задач.Добрыниной от 2025-04-10: Добавлены колонки продажи в себестоимости без буквы М за 60/30/7 дней по КАНАЛАМ ЦФО, ЮФО и ОБЩИЙ-------------
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_NO_M, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 60 дней (КП) без буквы М - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_60_DAYS_NO_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 60 дней (КП) без буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_60_DAYS_NO_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 60 дней (КП) без буквы М - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_NO_M, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 30 дней (КП) без буквы М - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_30_DAYS_NO_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 30 дней (КП) без буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_30_DAYS_NO_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 30 дней (КП) без буквы М - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_NO_M, 0), 0)                  AS `Себестоимость с НДС с КСП за последние 7 дней (КП) без буквы М - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_CFO_LAST_7_DAYS_NO_M, 0), 0)              AS `Себестоимость с НДС с КСП за последние 7 дней (КП) без буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_UFO_LAST_7_DAYS_NO_M, 0), 0)              AS `Себестоимость с НДС с КСП за последние 7 дней (КП) без буквы М - ЮФО`,
    ----------------------------------------------------------------------------------------------------------------------------------------------------
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_THIS_MONTH_PREV_YEAR_CFO, 0), 0)         AS `Продажи шт. в прошлом году этого месяца (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_ED_THIS_MONTH_PREV_YEAR_CFO, 0), 0)      AS `Продажи шт. в прошлом году этого месяца (Дистр.) - для ЕД - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO, 0), 0)                 AS `Продажи шт. за последние 60 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_ED_LAST_60_DAYS_CFO, 0), 0)              AS `Продажи шт. за последние 60 дней (Дистр.) - для ЕД - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO, 0), 0)                 AS `Продажи шт. за последние 30 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_ED_LAST_30_DAYS_CFO, 0), 0)              AS `Продажи шт. за последние 30 дней (Дистр.) - для ЕД - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO, 0), 0)                  AS `Продажи шт. за последние 7 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_ED_LAST_7_DAYS_CFO, 0), 0)               AS `Продажи шт. за последние 7 дней (Дистр.) - для ЕД - ЦФО`,
    ----------------------------------------------------------------------------------------------------------------------------------------------------
    --------Задач.Добрыниной от 2025-04-10: Добавлены колонки продажи в шт с буквы М/без буквы М за 60/30/7 дней ДИСТРИБЬЮЦИЯ ЦФО-----------------------------------
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO_M, 0), 0)               AS `Продажи шт. с буквы М за последние 60 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO_M, 0), 0)               AS `Продажи шт. с буквы М за последние 30 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO_M, 0), 0)                AS `Продажи шт. с буквы М за последние 7 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO_NO_M, 0), 0)            AS `Продажи шт. без буквы М за последние 60 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO_NO_M, 0), 0)            AS `Продажи шт. без буквы М за последние 30 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO_NO_M, 0), 0)             AS `Продажи шт. без буквы М за последние 7 дней (Дистр.) - ЦФО`,
    ----------------------------------------------------------------------------------------------------------------------------------------------------
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_THIS_MONTH_PREV_YEAR_CFO, 0), 0)    AS `Себестоимость с НДС с КСП в прошлом году этого месяца (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_ED_THIS_MONTH_PREV_YEAR_CFO, 0), 0) AS `Себестоимость с НДС с КСП в прошлом году этого месяца (Дистр.) - для ЕД - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO, 0), 0)            AS `Себестоимость с НДС с КСП за последние 60 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_ED_LAST_60_DAYS_CFO, 0), 0)         AS `Себестоимость с НДС с КСП за последние 60 дней (Дистр.) - для ЕД - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO, 0), 0)            AS `Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_ED_LAST_30_DAYS_CFO, 0), 0)         AS `Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - для ЕД - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO, 0), 0)             AS `Себестоимость с НДС с КСП за последние 7 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_ED_LAST_7_DAYS_CFO, 0), 0)          AS `Себестоимость с НДС с КСП за последние 7 дней (Дистр.) - для ЕД - ЦФО`,
    -----------------------------------------------------------------------------------------------------------------------------------------------------------
    --------Задач.Добрыниной от 2025-04-10: Добавлены колонки продажи в СЕБЕСТОИМОСТИ с буквы М/ без М за 60/30/7 дней ДИСТРИБЬЮЦИЯ ЦФО------------------------
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO_M, 0), 0)            AS `Себестоимость с НДС с КСП за последние 60 дней (Дистр.) с буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO_M, 0), 0)            AS `Себестоимость с НДС с КСП за последние 30 дней (Дистр.) с буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO_M, 0), 0)             AS `Себестоимость с НДС с КСП за последние 7 дней (Дистр.) с буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO_NO_M, 0), 0)         AS `Себестоимость с НДС с КСП за последние 60 дней (Дистр.) без буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO_NO_M, 0), 0)         AS `Себестоимость с НДС с КСП за последние 30 дней (Дистр.) без буквы М - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO_NO_M, 0), 0)          AS `Себестоимость с НДС с КСП за последние 7 дней (Дистр.) без буквы М - ЦФО`,
    ------------------------------------------------------------------------------------------------------------------------------------------------------------
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR, 0), 0)               AS `Продажи шт. в прошлом году этого месяца (ТД) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_CFO, 0), 0)           AS `Продажи шт. в прошлом году этого месяца (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_UFO, 0), 0)           AS `Продажи шт. в прошлом году этого месяца (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_60_DAYS, 0), 0)                       AS `Продажи шт. за последние 60 дней (ТД) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_60_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 60 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_60_DAYS_UFO, 0), 0)                   AS `Продажи шт. за последние 60 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_30_DAYS, 0), 0)                       AS `Продажи шт. за последние 30 дней (ТД) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_30_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 30 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_30_DAYS_UFO, 0), 0)                   AS `Продажи шт. за последние 30 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_7_DAYS, 0), 0)                        AS `Продажи шт. за последние 7 дней (ТД) - общий`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_7_DAYS_CFO, 0), 0)                    AS `Продажи шт. за последние 7 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_7_DAYS_UFO, 0), 0)                    AS `Продажи шт. за последние 7 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR, 0), 0)          AS `Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_CFO, 0), 0)      AS `Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_UFO, 0), 0)      AS `Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS, 0), 0)                  AS `Себестоимость с НДС с КСП за последние 60 дней (ТД) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_UFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS, 0), 0)                  AS `Себестоимость с НДС с КСП за последние 30 дней (ТД) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_UFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS, 0), 0)                   AS `Себестоимость с НДС с КСП за последние 7 дней (ТД) - общий`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_CFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_UFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЮФО`,
    ----------------------------------------------------------------------------------------------------------------------------------------------
    ----------------------- Добавлены столбцы продажи в ШТ/ в себестоимости Маркетпллейсы --------------------------------------------------------
    greatest(ifNull(SALES.AMOUNT_BUY_BY_MP_LAST_60_DAYS, 0), 0)                       AS `Продажи шт. за последние 60 дней МП`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_MP_LAST_30_DAYS, 0), 0)                       AS `Продажи шт. за последние 30 дней МП`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_MP_LAST_7_DAYS, 0), 0)                        AS `Продажи шт. за последние 7 дней МП`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_MP_LAST_60_DAYS, 0), 0)                  AS `Себестоимость с НДС с КСП за последние 60 дней (МП)`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_MP_LAST_30_DAYS, 0), 0)                  AS `Себестоимость с НДС с КСП за последние 30 дней (МП)`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_MP_LAST_7_DAYS, 0), 0)                   AS `Себестоимость с НДС с КСП за последние 7 дней (МП)`,
    -----------------------------------------------------------------------------------------------------------------------------------------------
    /* Информация об остатках */
    ifNull(RESTS.SUM_AMOUNT_TOTAL_TODAY, 0)                                           AS `Сумма остатка в шт. на {date} - общий`,
    ifNull(RESTS.SUM_AMOUNT_TOTAL_TODAY_CFO, 0)                                       AS `Сумма остатка в шт. на {date} - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_TOTAL_TODAY_UFO, 0)                                       AS `Сумма остатка в шт. на {date} - ЮФО`,
    ifNull(RESTS.SUM_NDS_TOTAL_TODAY, 0)                                              AS `Сумма остатка в руб. с НДС на {date} - общий`,
    ifNull(RESTS.SUM_NDS_TOTAL_TODAY_CFO, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - ЦФО`,
    ifNull(RESTS.SUM_NDS_TOTAL_TODAY_UFO, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_SANTENS_TODAY, 0)                                         AS `Сумма остатка в шт. на {date} - Сантенс`,
    ifNull(RESTS.SUM_NDS_SANTENS_TODAY, 0)                                            AS `Сумма остатка в руб. с НДС на {date} - Сантенс`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_6_TODAY, 0)                                        AS `Сумма остатка в шт. на {date} - буква О - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_6_TODAY_CFO, 0)                                    AS `Сумма остатка в шт. на {date} - буква О - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_6_TODAY_UFO, 0)                                    AS `Сумма остатка в шт. на {date} - буква О - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_6_TODAY, 0)                                           AS `Сумма остатка в руб. с НДС на {date} - буква О - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_6_TODAY_CFO, 0)                                       AS `Сумма остатка в руб. с НДС на {date} - буква О - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_6_TODAY_UFO, 0)                                       AS `Сумма остатка в руб. с НДС на {date} - буква О - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_11_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква Ц - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_11_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Ц - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_11_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Ц - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_11_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква Ц - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_11_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Ц - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_11_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Ц - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_13_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква М - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_13_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква М - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_13_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква М - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_13_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква М - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_13_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква М - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_13_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква М - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_29_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква Л - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_29_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Л - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_29_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Л - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_29_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква Л - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_29_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Л - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_29_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Л - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_32_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква Д - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_32_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Д - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_32_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Д - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_32_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква Д - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_32_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Д - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_32_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Д - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_38_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква Й - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_38_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Й - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_38_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Й - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_38_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква Й - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_38_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Й - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_38_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Й - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_44_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква И - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_44_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква И - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_44_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква И - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_44_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква И - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_44_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква И - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_44_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква И - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_70_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква Y - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_70_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Y - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_70_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Y - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_70_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква Y - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_70_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Y - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_70_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Y - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_72_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква I (ай) - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_72_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква I (ай) - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_72_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква I (ай) - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_72_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква I (ай) - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_72_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква I (ай) - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_72_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква I (ай) - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_76_TODAY, 0)                                       AS `Сумма остатка в шт. на {date} - буква Щ - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_76_TODAY_CFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Щ - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_76_TODAY_UFO, 0)                                   AS `Сумма остатка в шт. на {date} - буква Щ - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_76_TODAY, 0)                                          AS `Сумма остатка в руб. с НДС на {date} - буква Щ - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_76_TODAY_CFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Щ - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_76_TODAY_UFO, 0)                                      AS `Сумма остатка в руб. с НДС на {date} - буква Щ - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_7_25_27_TODAY, 0)                                  AS `Сумма остатка в шт. на {date} - буквы (А, З, Е) - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_7_25_27_TODAY_CFO, 0)                              AS `Сумма остатка в шт. на {date} - буквы (А, З, Е) - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_7_25_27_TODAY_UFO, 0)                              AS `Сумма остатка в шт. на {date} - буквы (А, З, Е) - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_7_25_27_TODAY, 0)                                     AS `Сумма остатка в руб. с НДС на {date} - буквы (А, З, Е) - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_7_25_27_TODAY_CFO, 0)                                 AS `Сумма остатка в руб. с НДС на {date} - буквы (А, З, Е) - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_7_25_27_TODAY_UFO, 0)                                 AS `Сумма остатка в руб. с НДС на {date} - буквы (А, З, Е) - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_26_31_TODAY, 0)                                    AS `Сумма остатка в шт. на {date} - буквы (Я, Ф) - общий`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_26_31_TODAY_CFO, 0)                                AS `Сумма остатка в шт. на {date} - буквы (Я, Ф) - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_26_31_TODAY_UFO, 0)                                AS `Сумма остатка в шт. на {date} - буквы (Я, Ф) - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_26_31_TODAY, 0)                                       AS `Сумма остатка в руб. с НДС на {date} - буквы (Я, Ф) - общий`,
    ifNull(RESTS.SUM_NDS_GROUPS_26_31_TODAY_CFO, 0)                                   AS `Сумма остатка в руб. с НДС на {date} - буквы (Я, Ф) - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_26_31_TODAY_UFO, 0)                                   AS `Сумма остатка в руб. с НДС на {date} - буквы (Я, Ф) - ЮФО`,
    /* Информация о товаре в пути */
    ifNull(IN_THE_WAY.AMOUNT_CFO, 0)                                                  AS `Кол-во в пути на ЦС на {date}`,
    ifNull(IN_THE_WAY.NDS_KSP_CFO, 0)                                                 AS `Себестоимость в руб. в пути на ЦС на {date}`,
    ifNull(IN_THE_WAY.AMOUNT_UFO, 0)                                                  AS `Кол-во в пути на РС на {date}`,
    ifNull(IN_THE_WAY.NDS_KSP_UFO, 0)                                                 AS `Себестоимость в руб. в пути на РС на {date}`,
    /* Информацию о кол-ве поставщиков и кол-ве их товаров */
    ifNull(PRICE.COUNT_PROVIDERS, 0)                                                  AS `Кол-во постащиков на {date} - общий`,
    ifNull(PRICE.COUNT_PROVIDERS_CFO, 0)                                              AS `Кол-во постащиков на {date} - ЦФО`,
    ifNull(PRICE.COUNT_PROVIDERS_UFO, 0)                                              AS `Кол-во постащиков на {date} - ЮФО`,
    ifNull(PRICE.SUM_AMOUNT, 0)                                                       AS `Сумма кол-ва предложенных к продаже на {date} - общий`,
    ifNull(PRICE.SUM_AMOUNT_CFO, 0)                                                   AS `Сумма кол-ва предложенных к продаже на {date} - ЦФО`,
    ifNull(PRICE.SUM_AMOUNT_UFO, 0)                                                   AS `Сумма кол-ва предложенных к продаже на {date} - ЮФО`,
    /* Информация о буферах */
    BUFFERS.SUM_BUFFER_CFO AS `Буфер - ЦФО`,
    BUFFERS.SUM_BUFFER_UFO AS `Буфер - ЮФО`,
    /* Расширенная информация о симиларе */
    MEDS.VITAL_MED                                                                    AS `Признак ЖВ/не ЖВ`,
    MEDS.MNN                                                                          AS `МНН`,
    MEDS.GOODS_GROUP                                                                  AS `Товарная группа (ТГ)`,
    MEDS.GOODS_CATEGORY                                                               AS `Товарная категория (ТК)`,
    MEDS.GOODS_SUBCATEGORY                                                            AS `Товарная подкатегория (ПК)`,
    MEDS.VOLUME                                                                       AS `Объем, см3`,
    MEDS.QUANTITY_PACK                                                                AS `Кол-во в упаковке`,
    MEDS.UNIT_MEASURE                                                                 AS `Единица измерения`,
    MEDS.GOODS_TOP                                                                    AS `Топ 1000`,
    MEDS.ABCXYZ                                                                       AS `ABCXYZ`,
    MEDS.SEASONALITY                                                                  AS `Сезонность`,
    MEDS.STM                                                                          AS `СТМ`,
    MEDS.MIX_LOGISTIC                                                                 AS `Признак смешанной логистики`,
    MEDS.FIX_ROZN                                                                     AS `Закрепленный асс. ТД`,
    MEDS.GOODS_COM                                                                    AS `Признак коммерческого ассор-та - общий (ЦФО и/или ЮФО)`,
    MEDS.GOODS_COM_CFO                                                                AS `Признак коммерческого ассор-та - ЦФО`,
    MEDS.GOODS_COM_UFO                                                                AS `Признак коммерческого ассор-та - ЮФО`,
    MEDS.CHANNEL_OWNER_CFO                                                            AS `Канал сбыта - ЦФО`,
    MEDS.CHANNEL_OWNER_UFO                                                            AS `Канал сбыта - ЮФО`,
    MEDS.CONTRACT                                                                     AS `Законтрактованность`,
    MEDS.IS_DBL_BUF                                                                   AS `В проекте Двойной буфер на {date}`,
    /* Информация по заказам */                                                
    PRCH_LISTS.COMMENTS_OUTZ                                                          AS `Комментарий ОУТЗ из АЛ`,
    PRCH_LISTS.SIGN_DEFECTURE                                                         AS `Признак дефектуры из АЛ`,
    PRCH_LISTS.EXP_DATE_DEFECTURE                                                     AS `Срок окончания дефектуры из АЛ`
    /*
    Предварительная сортировка
    , arraySum([
        COLUMNS('.*') EXCEPT(
            `SIMILARS_CODE (Код аналога)`,
            `Наименование`,
            `Концерн`,
            `Кол-во постащиков`,
            `Сумма кол-ва предложенных к продаже`,
            `Признак ЖВ/не ЖВ`,
            `МНН`,
            `Товарная группа (ТГ)`,
            `Товарная категория (ТК)`,
            `Товарная подкатегория (ПК)`,
            `Объем, см3`,
            `Кол-во в упаковке`,
            `Единица измерения`,
            `Топ 1000`,
            `ABCXYZ`,
            `СТМ`,
            `Признак смешанной логистики`,
            `Признак коммерческого ассор-та`,
            `Канал сбыта`,
            `Законтрактованность`,
            `В проекте Двойной буфер`
        )
        APPLY (
            col -> assumeNotNull(toInt64(multiIf(
                toTypeName(col) = 'String',
                col IS NOT NULL AND col <> '',
                toTypeName(col) = 'Date',
                col <> '1970.01.01',
                col IS NOT NULL AND col <> 0
                1
            )))
        )
    ]) AS AWD */
/* Начинаем с SALES, т.к. в ней больше общий записей */
FROM MEDS
LEFT JOIN RESTS ON
    RESTS.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN IN_THE_WAY ON
    IN_THE_WAY.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN PRICE ON
    PRICE.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN SALES ON
    SALES.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN PRCH_LISTS ON
    PRCH_LISTS.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN BUFFERS ON
    BUFFERS.SIMILARS_CODE = MEDS.SIMILARS_CODE
ORDER BY
    MEDS.SIMILARS_CODE
'''  # noqa: E501

GET_DATA_QUERY_2 = '''
/*
Все запросы формируем по SIMILARS_CODE, т.к. часть данных
есть только по SIMILARS_CODE, из-за чего либо + огромный подзапрос,
либо неверные данные при join-e + предварительная группировка
хорошо оптимизирует итоговый запрос.

Исторические продажи могут не совпадать из-за возвратов
*/
WITH
/*
Формируем таблицу с остатками в кол-ве и рублях
+ склад Сантенс + по каждой букве на указанную дату
*/
RESTS AS (
    SELECT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        /* Сумма остатка в шт. на сегодняшний день - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_TOTAL_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_TOTAL_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_TOTAL_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_TOTAL_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - ОМЛYЩ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЦФО'
            AND RESTS.GOODS_GROUPS IN (
                6, 13, 29, 70, 76
            )
        ) AS SUM_AMOUNT_GROUPS_OMLUSH_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - ОМЛYЩ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЮФО'
            AND RESTS.GOODS_GROUPS IN (
                6, 13, 29, 70, 76
            )
        ) AS SUM_AMOUNT_GROUPS_OMLUSH_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - ОМЛYЩ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЦФО'
            AND RESTS.GOODS_GROUPS IN (
                6, 13, 29, 70, 76
            )
        ) AS SUM_NDS_GROUPS_OMLUSH_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - ОМЛYЩ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЮФО'
            AND RESTS.GOODS_GROUPS IN (
                6, 13, 29, 70, 76
            )
        ) AS SUM_NDS_GROUPS_OMLUSH_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - АЗ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЦФО'
            AND RESTS.GOODS_GROUPS IN (
                7, 25
            )
        ) AS SUM_AMOUNT_GROUPS_AZ_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - АЗ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.DISTRICT = 'ЮФО'
            AND RESTS.GOODS_GROUPS IN (
                7, 25
            )
        ) AS SUM_AMOUNT_GROUPS_AZ_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - АЗ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЦФО'
            AND RESTS.GOODS_GROUPS IN (
                7, 25
            )
        ) AS SUM_NDS_GROUPS_AZ_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - АЗ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.DISTRICT = 'ЮФО'
            AND RESTS.GOODS_GROUPS IN (
                7, 25
            )
        ) AS SUM_NDS_GROUPS_AZ_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - Сантенс (только ЦФО) */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.STORAGE = 35
        ) AS SUM_AMOUNT_SANTENS_TODAY,
        /* Сумма остатка в руб. на сегодняшний день - Сантенс (только ЦФО) */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.STORAGE = 35
        ) AS SUM_NDS_SANTENS_TODAY,
        /* Сумма остатка в шт. на сегодняшний день - буква О - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_6_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква О - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_6_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква О - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_6_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква О - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 6
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_6_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Ц - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_11_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Ц - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_11_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Ц - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_11_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Ц - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 11
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_11_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква М - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_13_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква М - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_13_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква М - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_13_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква М - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 13
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_13_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Л - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_29_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Л - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_29_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Л - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_29_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Л - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 29
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_29_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Д - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_32_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Д - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_32_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Д - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_32_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Д - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 32
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_32_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Й - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_38_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Й - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_38_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Й - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_38_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Й - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 38
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_38_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква И - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_44_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква И - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_44_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква И - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_44_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква И - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 44
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_44_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Y - ЦФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_70_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Y - ЮФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_70_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Y - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_70_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Y - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 70
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_70_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква I - ЦФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_72_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква I - ЮФО*/
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_72_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква I - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_72_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква I - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 72
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_72_TODAY_UFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Щ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_76_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буква Щ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_76_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Щ - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_76_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буква Щ - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS = 76
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_76_TODAY_UFO,
        /* ГРУППЫ БУКВ */
        /* Сумма остатка в шт. на сегодняшний день - буквы (А, З, Е) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_7_25_27_TODAY_CFO,
        /* Сумма остатка в шт. на сегодняшний день - буквы (А, З, Е) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_7_25_27_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (А, З, Е) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_7_25_27_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (А, З, Е) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (7, 25, 27)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_7_25_27_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_AMOUNT_GROUPS_26_31_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_AMOUNT_GROUPS_26_31_TODAY_UFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЦФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЦФО'
        ) AS SUM_NDS_GROUPS_26_31_TODAY_CFO,
        /* Сумма остатка в руб. на сегодняшний день - буквы (Я, Ф) - ЮФО */
        sumIf(
            ifNull(RESTS.AMOUNT * LST.PRICE1, 0),
            RESTS.GOODS_GROUPS IN (26, 31)
            AND RESTS.DISTRICT = 'ЮФО'
        ) AS SUM_NDS_GROUPS_26_31_TODAY_UFO
    /* Формируем таблицу с ценами из накладных (строки документов) */
    FROM (
        SELECT
            LST,
            PRICE1
        FROM opt_prod.BI_LST
    ) AS LST
    /* Выбираем остатки и сроки хранения */
    INNER JOIN (
        SELECT
            MEDS,
            LST,
            AMOUNT,
            STORAGE,
            GOODS_GROUPS,
            if(STORAGE IN (36, 39), 'ЮФО', 'ЦФО') AS DISTRICT
        FROM opt_prod.BI_RESTS
        WHERE
            TRUNC_ONDATE = toDate('{date}')
            AND AMOUNT > 0
            /*
            ЦФО:
            15 - ООО "Здравсервис"
            ЮФО:
            26 - ООО "Здравсервис Юг"
            126 - ОП ООО Здравсервис(Краснодар)
            */
            AND DEPTS IN (15, 26, 126)
            /*
            ЦФО:
            31 - Медикаменты (РТ)
            35 - Сантэнс (Отв. хранение)
            ЮФО:
            36 - Медикаменты Краснодар
            */
            AND STORAGE IN (31, 35, 36, 39)
            /*
            6 - О (Общие, для всех)
            7 - А (Только для аптек)
            11 - Ц (Товар ВМТ)
            13 - М (Маркетинг)
            25 - З (Закупка под отв-ть Розницы)
            26 - Я (СТМ для коммерции)
            27 - Е (Товар под E-Commerce Розницы )
            29 - Л (Товар ПрофитМед)
            31 - Ф (Товар для ИРИС (Озон, WB))
            32 - Д (Товар для дистрибьюции)
            38 - Й (Предоплатный товар)
            44 - И (Дефицитный товар)
            70 - Y (Товар под двойной буфер)
            72 - I (Товар для Ирис опт)
            76 - Щ (Товар для распродажи)
            */
            AND GOODS_GROUPS IN (
                6, 7, 11, 13, 25, 26, 27,
                29, 31, 32, 38, 44, 70, 72, 76
            )
    ) AS RESTS ON
        RESTS.LST = LST.LST
    INNER JOIN (
        SELECT
            MEDS,
            SIMILARS_CODE
        FROM opt_prod.BI_MEDS
    ) AS MEDS ON
        MEDS.MEDS = RESTS.MEDS
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу из прайсов поставщиков с кол-вом
поставщиков и кол-вом товаров, которые они могут предоставить
за прошлый рабочий день недели
*/
PRICE AS (
    SELECT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        minIf(
            PRICE.PRICE,
            PRICE.PROVIDERS = 550070
        ) PRICE_MIN_BY_PHARM_SM_CFO,
        minIf(
            PRICE.PRICE,
            PRICE.PROVIDERS = 621394
        ) PRICE_MIN_BY_PHARM_SM_UFO,
        minIf(
            PRICE.PRICE,
            PROVIDERS.DISTRICT = 'ЦФО'
        ) AS PRICE_MIN_BY_ALL_CFO,
        minIf(
            PROVIDERS.FULL_NAME,
            PROVIDERS.DISTRICT = 'ЦФО'
        ) AS PRICE_PROVIDERS_NAME_MIN_BY_ALL_CFO,
        minIf(
            PRICE.PRICE,
            PROVIDERS.DISTRICT = 'ЮФО'
        ) AS PRICE_MIN_BY_ALL_UFO,
        minIf(
            PROVIDERS.FULL_NAME,
            PROVIDERS.DISTRICT = 'ЮФО'
        ) AS PRICE_PROVIDERS_NAME_MIN_BY_ALL_UFO
    FROM (
        SELECT
            AMOUNT,
            PROVIDERS,
            PRICE,
            MEDS
        FROM
            opt_prod.BI_PROVIDERS_PRICE
        WHERE
            PRICE > 0
            AND AMOUNT > 0
            /* Если сегодня понедельник, тогда берем пятницу, иначе - вчерашний день  */
            AND LOAD_DATE = IF(
                toDayOfWeek(toDate('{date}')) = 1,
                today() - 3,
                today() - 1
            )
            AND (
                date_diff(
                    'day',
                    LOAD_DATE,
                    GOOD_TIME
                ) >= 365
                OR GOOD_TIME IS NULL
            )
    ) AS PRICE
    INNER JOIN (
        SELECT
            PROVIDERS,
            FULL_NAME,
            /*
            26 - ООО "Здравсервис Юг"
            126 - ОП ООО Здравсервис(Краснодар)
            */
            if(DEPTS IN (26, 126), 'ЮФО', 'ЦФО') AS DISTRICT
        FROM
            opt_prod.BI_PROVIDERS
        WHERE
            /* Убираем "% Торги" (первая буква может отличаться) */
            FULL_NAME NOT LIKE '%орги%'
            /* Убираем все прайсы за исключением ООО "Агроресурсы" - прайс */
            AND (
                FULL_NAME NOT LIKE '%прайс%'
                OR PROVIDERS IN (
                    577745,  /* Исключение: "ООО "Агроресурсы" - прайс" */
                    550070,  /* Для отчета - "Фарм_СМ Москва прайс" */
                    621394   /* Для отчета - "Фарм_СМ Краснодар прайс" */
                )
            )
            AND (
                /* Признак ОУТЗ */
                OUTS_SIGN = 1
                /* 161763 - АО "ЦВ "Протек" (Москва) */
                OR PROVIDERS = 161763
            )
            /* Исключаем поставщика "ЖНВЛС", он является справочным */
            AND PROVIDERS <> 161177
    ) AS PROVIDERS ON
        PROVIDERS.PROVIDERS = PRICE.PROVIDERS
    INNER JOIN opt_prod.BI_MEDS AS MEDS ON
        MEDS.MEDS = PRICE.MEDS
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу о продажах по SALES_SUBSPECIES (ANALYTICAL_ACCOUNT - устаревшее)
в разрезе этого месяца прошлого года (с первого по последнее число),
за последние 60 и 30 дней (не включая указанный день) + для некоторых 90/180/365
*/
SALES AS (
    SELECT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        /* Продажи шт. в прошлом году этого месяца (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_CFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_CFO,
        /* Продажи шт. в прошлом году этого месяца (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_UFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_UFO,
        /* Продажи шт. за последние 365 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_365_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 365 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_365_DAYS_CFO,
        /* Продажи шт. за последние 365 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_365_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 365 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_365_DAYS_UFO,
        /* Продажи шт. за последние 180 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_180_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 180 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_180_DAYS_CFO,
        /* Продажи шт. за последние 180 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_180_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 180 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_180_DAYS_UFO,
        /* Продажи шт. за последние 90 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_90_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 90 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_90_DAYS_CFO,
        /* Продажи шт. за последние 90 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_90_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 90 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_90_DAYS_UFO,
        /* Продажи шт. за последние 60 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_60_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_CFO,
        /* Продажи шт. за последние 60 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_60_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_UFO,
        /* Продажи шт. за последние 30 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_30_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_CFO,
        /* Продажи шт. за последние 30 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_30_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_UFO,
        /* Продажи шт. за последние 7 дней (КП) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_7_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЦФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_CFO,
        /* Продажи шт. за последние 7 дней (КП) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS AMOUNT_BUY_BY_KOM_LAST_7_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (КП) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Коммерческие продажи ЮФО'
        ) AS SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_UFO,
        /* Продажи шт. в прошлом году этого месяца (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_THIS_MONTH_PREV_YEAR_CFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_THIS_MONTH_PREV_YEAR_CFO,
        /* Продажи шт. за последние 365 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_365_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 365 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_365_DAYS_CFO,
        /* Продажи шт. за последние 180 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_180_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 180 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_180_DAYS_CFO,
        /* Продажи шт. за последние 90 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_90_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 90 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_90_DAYS_CFO,
        /* Продажи шт. за последние 60 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO,
        /* Продажи шт. за последние 30 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO,
        /* Продажи шт. за последние 7 дней (Дистр.) */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (Дистр.) */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Дистрибьюторские продажи'
        ) AS SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO,
        /* Продажи шт. в прошлом году этого месяца (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_CFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_CFO,
        /* Продажи шт. в прошлом году этого месяца (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_UFO,
        /* Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_UFO,
        /* Продажи шт. за последние 365 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_365_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 365 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_365_DAYS_CFO,
        /* Продажи шт. за последние 365 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_365_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 365 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 365, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_365_DAYS_UFO,
        /* Продажи шт. за последние 180 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_180_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 180 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_180_DAYS_CFO,
        /* Продажи шт. за последние 180 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_180_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 180 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 180, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_180_DAYS_UFO,
        /* Продажи шт. за последние 90 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_90_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 90 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_90_DAYS_CFO,
        /* Продажи шт. за последние 90 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_90_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 90 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 90, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_90_DAYS_UFO,
        /* Продажи шт. за последние 60 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_60_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_CFO,
        /* Продажи шт. за последние 60 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_60_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 60, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_UFO,
        /* Продажи шт. за последние 30 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_30_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_CFO,
        /* Продажи шт. за последние 30 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_30_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 30, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_UFO,
        /* Продажи шт. за последние 7 дней (ТД) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS AMOUNT_BUY_BY_TD_LAST_7_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Тула'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_CFO,
        /* Продажи шт. за последние 7 дней (ТД) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS AMOUNT_BUY_BY_TD_LAST_7_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                date_sub(DAY, 6, toDate('{date}'))
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES = 'Реализация в собственную розничную сеть Краснодар'
        ) AS SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_UFO,
        /* Продажи шт. за последние 365 дней (КП + Дистр) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 365 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Дистрибьюторские продажи'
            )
        ) AS AMOUNT_BY_KP_DISTR_LAST_365_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 365 дней (КП + Дистр) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 365 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Дистрибьюторские продажи'
            )
        ) AS SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_365_DAYS_CFO,
        /* Продажи шт. за последние 365 дней (КП, дистра- нету) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 365 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО',
            )
        ) AS AMOUNT_BY_KP_DISTR_LAST_365_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 365 дней (КП, дистра- нету) - ЮФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 365 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО',
            )
        ) AS SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_365_DAYS_UFO,
        /* Продажи шт. за последние 180 дней (КП + Дистр) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 180 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Дистрибьюторские продажи'
            )
        ) AS AMOUNT_BY_KP_DISTR_LAST_180_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 180 дней (КП + Дистр) - ЦФО */
        sumIf(
            SALES.SUM_COST_SNDS,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 180 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Дистрибьюторские продажи'
            )
        ) AS SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_180_DAYS_CFO,
        /* Продажи шт. за последние 180 дней (КП, дистра- нету) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 180 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО',
            )
        ) AS AMOUNT_BY_KP_DISTR_LAST_180_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 180 дней (КП, дистра- нету) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 180 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО',
            )
        ) AS SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_180_DAYS_UFO,
        /* Продажи шт. за последние 90 дней (КП + Дистр) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 90 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Дистрибьюторские продажи'
            )
        ) AS AMOUNT_BY_KP_DISTR_LAST_90_DAYS_CFO,
        /* Себестоимость с НДС с КСП за последние 90 дней (КП + Дистр) - ЦФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 90 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЦФО',
                'Дистрибьюторские продажи'
            )
        ) AS SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_90_DAYS_CFO,
        /* Продажи шт. за последние 90 дней (КП, дистра- нету) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 90 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО',
            )
        ) AS AMOUNT_BY_KP_DISTR_LAST_90_DAYS_UFO,
        /* Себестоимость с НДС с КСП за последние 90 дней (КП, дистра- нету) - ЮФО */
        sumIf(
            SALES.AMOUNT,
            SALES.ONDATE BETWEEN
                toDate('{date}') - INTERVAL 90 DAY
                AND toDate('{date}')
            AND SALES.SALES_SUBSPECIES IN (
                'Коммерческие продажи ЮФО',
            )
        ) AS SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_90_DAYS_UFO
    FROM (
        SELECT
            DDATE AS ONDATE,
            AMOUNT,
            SUM_COST_SNDS,
            MEDS,
            CUSTOMERS,
            SALES_SUBSPECIES
        FROM opt_prod.BI_SALES_NEW
        WHERE
            (
                /*
                Все закомментировано, т.к. теперь нужны все последние 365 дней,
                из-за новых колонок для Ягорь Наталья Михайловна

                Первый и последний месяц указанной даты прошлого года
                ONDATE BETWEEN
                    toStartOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                    AND toLastDayOfMonth(date_sub(YEAR, 1, toDate('{date}')))
                OR
                С 60 дней назад указанного дня по указанный день
                ONDATE BETWEEN
                    date_sub(DAY, 60, toDate('{date}'))
                    AND toDate('{date}')
                */
                ONDATE BETWEEN toDate('{date}') - INTERVAL 1 YEAR AND toDate('{date}')
            )
            AND SALES_SUBSPECIES IN (
                'Реализация в собственную розничную сеть Тула',
                'Реализация в собственную розничную сеть Краснодар',
                'Коммерческие продажи ЦФО',
                'Коммерческие продажи ЮФО',
                'Дистрибьюторские продажи'
            )
            /* Убираем виртуалки
             * ОБЛФАРМ: согласовано с Добрыниной 2024.07.12
             * АлькорФарм: согласовано с Добрыниной 2024.07.12
             * НЕО-ФАРМ: согласовано с Добрыниной {date}
             */
            AND CUSTOMERS NOT IN (
                576190,  /* ООО "ОБЛФАРМ" */
                585895,  /* ООО "АлькорФарм" */
                511330,   /* ООО "НЕО-ФАРМ" г.Москва (склад) */
                651677   /* ООО "Ультрафарм" */
            )
            /*
            15 - ООО "Здравсервис"
            26 - ООО "Здравсервис Юг"
            126 - ОП ООО Здравсервис(Краснодар)
            */
            AND DEPTS IN (15, 26, 126)
            /*
            31 - Медикаменты (РТ) / (ФД) / (ТКЗ)
            32 - Медикаменты (ЛПУ)
            34 - Склад ПКУ
            35 - Сантэнс (Отв. хранение)
            36 - Медикаменты Краснодар
            */
            AND STORAGE IN (31, 32, 34, 35, 36, 39)
            /* Исключаем возвраты */
            AND DOC NOT IN (
                SELECT DOC FROM opt_prod.BI_DOC
                WHERE DTYPE = 6002
            )
    ) AS SALES
    INNER JOIN (
        SELECT
            CUSTOMERS,
            /* Признак единого дистрибьютора */
            FULL_NAME LIKE '% ЕД%' AS IS_ED
        FROM
            opt_prod.BI_CUSTOMERS
        WHERE
            OWNER_FIRM IS NULL
    ) AS CUSTOMERS ON
        CUSTOMERS.CUSTOMERS = SALES.CUSTOMERS
    INNER JOIN (
        SELECT
            MEDS,
            SIMILARS_CODE
        FROM opt_prod.BI_MEDS
    ) AS MEDS ON
        MEDS.MEDS = SALES.MEDS
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу по заказам из симфони с доп.данными
за прошлый рабочий день недели
*/
PRCH_LISTS AS (
    SELECT
        SIMILARS_CODE,
        COMMENTS_OUTZ,
        SIGN_DEFECTURE,
        if(EXP_DATE_DEFECTURE IS NULL, NULL, EXP_DATE_DEFECTURE::Date) AS EXP_DATE_DEFECTURE
    FROM
        opt_prod.BI_PRCH_LISTS
    WHERE
        /* Если сегодня понедельник, тогда берем пятницу, иначе - вчерашний день  */
        CREATE_DATE = IF(
            toDayOfWeek(toDate('{date}')) = 1,
            today() - 3,
            today() - 1
        )
        AND (
            COMMENTS_OUTZ IS NOT NULL
            OR SIGN_DEFECTURE IS NOT NULL
            OR EXP_DATE_DEFECTURE IS NOT NULL
        )
),
/* Формируем таблицу с буферами */
BUFFERS AS (
    SELECT
        SIMILARS_CODE,
        SUM(BUFFER_CFO) AS SUM_BUFFER_CFO,
        SUM(BUFFER_UFO) AS SUM_BUFFER_UFO
    FROM
        opt_prod.BUFFER_LISTS_TABLE
    WHERE
        DDATE = today()
    GROUP BY
        SIMILARS_CODE
),
/*
Формируем таблицу симиларов, которые есть
в предыдущих запросах, с информацией о медсах.
*/
MEDS AS (
    SELECT DISTINCT
        MEDS.SIMILARS_CODE AS SIMILARS_CODE,
        MEDS.MED_NAME AS MED_NAME,
        MEDS_2.IRIS_CODE AS IRIS_CODE,
        MEDS_2.PROVIDER_NAME AS PROVIDER_NAME,
        MEDS.CONCERNS AS CONCERNS,
        MEDS.CONCERN_NAME AS CONCERN_NAME,
        MEDS.VITAL_MED AS VITAL_MED,
        MEDS.MNN AS MNN,
        MEDS.GOODS_GROUP AS GOODS_GROUP,
        MEDS.GOODS_CATEGORY AS GOODS_CATEGORY,
        MEDS.GOODS_SUBCATEGORY AS GOODS_SUBCATEGORY,
        MEDS.VOLUME AS VOLUME,
        MEDS.QUANTITY_PACK AS QUANTITY_PACK,
        MEDS.UNIT_MEASURE AS UNIT_MEASURE,
        MEDS.ABCXYZ AS ABCXYZ,
        MEDS.SEASONALITY AS SEASONALITY,
        if(MEDS.GOODS_TOP = '-', 'Нет', 'Да') AS GOODS_TOP,
        MEDS.STM AS STM,
        if(MEDS.MIX_LOGISTIC, 'Да', 'Нет') AS MIX_LOGISTIC,
        MEDS.FIX_ROZN AS FIX_ROZN,
        MEDS.GOODS_COM_CFO AS GOODS_COM_CFO,
        MEDS.GOODS_COM_UFO AS GOODS_COM_UFO,
        MEDS.CHANNEL_OWNER_CFO AS CHANNEL_OWNER_CFO,
        MEDS.CHANNEL_OWNER_UFO AS CHANNEL_OWNER_UFO,
        If(
            MEDS.GOODS_COM_CFO = 'Да' OR MEDS.GOODS_COM_UFO = 'Да',
            'Да',
            'Нет'
        ) AS GOODS_COM,
        /* Проверяем наличие этого симилара в "Двойном Буфере" */
        if(
            MEDS.SIMILARS_CODE IN (
                SELECT DISTINCT
                    SIMILARS_CODE
                FROM
                    opt_prod.DBL_BUF_SIMILAR_LIST_TABLE
                WHERE
                    toDate(today()) BETWEEN
                        LOAD_DATE AND END_DATE
            ), 'Да', 'Нет'
        ) AS IS_DBL_BUF,
        ifNull(
            CONTRACT.HAS_PRODUCERS_PRICE,
            'Не законтрактованный'
        ) AS CONTRACT
    FROM
        opt_prod.SIMILARS_VIEW AS MEDS
    LEFT JOIN opt_prod.SIMILAR_CONTRACT_TABLE AS CONTRACT ON
        CONTRACT.SIMILARS_CODE = MEDS.SIMILARS_CODE
    LEFT ANY JOIN 
        (
        SELECT
    		SIMILARS_CODE,
    		IRIS_CODE,
    		bp.FULL_NAME AS PROVIDER_NAME
    	FROM
    		opt_prod.BI_MEDS bm
    	LEFT ANY JOIN 
    		opt_prod.BI_PROVIDERS bp ON bp.PROVIDERS = bm.PROVIDERS 
        WHERE
            IRIS_CODE IS NOT NULL
    	GROUP BY
    		1, 2, 3
        ) MEDS_2 ON MEDS.SIMILARS_CODE = MEDS_2.SIMILARS_CODE
    WHERE
        /*
        Выбираем только те симилары, которые были в
        SALES, RESTS, PRCH_LISTS, IN_THE_WAY
        */
        MEDS.SIMILARS_CODE IN (
            SELECT
                SIMILARS_CODE
            FROM (
                SELECT SIMILARS_CODE FROM SALES
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM RESTS
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM PRCH_LISTS
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM PRICE
                UNION DISTINCT
                SELECT SIMILARS_CODE FROM BUFFERS 
            )
        )
)
SELECT
    /* Базовая информация о симиларе */
    MEDS.SIMILARS_CODE                                                                  AS `SIMILARS_CODE (Код аналога)`,
    MEDS.MED_NAME                                                                       AS `Наименование`,
    MEDS.CONCERN_NAME                                                                   AS `Концерн`,
    MEDS.IRIS_CODE																	    AS `ИРИС код`,
    MEDS.PROVIDER_NAME                                                                  AS `Поставщик`,
    /* Информация о продажах */
    /*
    По просьбе Леонович, от 2024.03.28,
    все продажи меньше нуля установить в 0
    */
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_CFO, 0), 0)            AS `Продажи шт. в прошлом году этого месяца (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_CFO, 0), 0)       AS `Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_THIS_MONTH_PREV_YEAR_UFO, 0), 0)            AS `Продажи шт. в прошлом году этого месяца (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_THIS_MONTH_PREV_YEAR_UFO, 0), 0)       AS `Себестоимость с НДС с КСП в прошлом году этого месяца (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_365_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 365 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_365_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 365 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_365_DAYS_UFO, 0), 0)                   AS `Продажи шт. за последние 365 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_365_DAYS_UFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 365 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_180_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 180 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_180_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 180 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_180_DAYS_UFO, 0), 0)                   AS `Продажи шт. за последние 180 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_180_DAYS_UFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 180 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_90_DAYS_CFO, 0), 0)                    AS `Продажи шт. за последние 90 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_90_DAYS_CFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 90 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_90_DAYS_UFO, 0), 0)                    AS `Продажи шт. за последние 90 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_90_DAYS_UFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 90 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_60_DAYS_CFO, 0), 0)                    AS `Продажи шт. за последние 60 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_CFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 60 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_60_DAYS_UFO, 0), 0)                    AS `Продажи шт. за последние 60 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_60_DAYS_UFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 60 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_30_DAYS_CFO, 0), 0)                    AS `Продажи шт. за последние 30 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_CFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 30 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_30_DAYS_UFO, 0), 0)                    AS `Продажи шт. за последние 30 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_30_DAYS_UFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 30 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_7_DAYS_CFO, 0), 0)                     AS `Продажи шт. за последние 7 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_CFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 7 дней (КП) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_KOM_LAST_7_DAYS_UFO, 0), 0)                     AS `Продажи шт. за последние 7 дней (КП) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KOM_LAST_7_DAYS_UFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 7 дней (КП) - ЮФО`,
    /* Дистр */
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_THIS_MONTH_PREV_YEAR_CFO, 0), 0)           AS `Продажи шт. в прошлом году этого месяца (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_THIS_MONTH_PREV_YEAR_CFO, 0), 0)      AS `Себестоимость с НДС с КСП в прошлом году этого месяца (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_365_DAYS_CFO, 0), 0)                  AS `Продажи шт. за последние 365 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_365_DAYS_CFO, 0), 0)             AS `Себестоимость с НДС с КСП за последние 365 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_180_DAYS_CFO, 0), 0)                  AS `Продажи шт. за последние 180 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_180_DAYS_CFO, 0), 0)             AS `Себестоимость с НДС с КСП за последние 180 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_90_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 90 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_90_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 90 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_60_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 60 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_60_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 60 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_30_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 30 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_30_DAYS_CFO, 0), 0)              AS `Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_DIST_LAST_7_DAYS_CFO, 0), 0)                    AS `Продажи шт. за последние 7 дней (Дистр.) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_DIST_LAST_7_DAYS_CFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 7 дней (Дистр.) - ЦФО`,
    /* ТД */
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_CFO, 0), 0)             AS `Продажи шт. в прошлом году этого месяца (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_CFO, 0), 0)         AS `Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_THIS_MONTH_PREV_YEAR_UFO, 0), 0)             AS `Продажи шт. в прошлом году этого месяца (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_THIS_MONTH_PREV_YEAR_UFO, 0), 0)        AS `Себестоимость с НДС с КСП в прошлом году этого месяца (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_365_DAYS_CFO, 0), 0)                    AS `Продажи шт. за последние 365 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_365_DAYS_CFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 365 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_365_DAYS_UFO, 0), 0)                    AS `Продажи шт. за последние 365 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_365_DAYS_UFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 365 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_180_DAYS_CFO, 0), 0)                    AS `Продажи шт. за последние 180 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_180_DAYS_CFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 180 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_180_DAYS_UFO, 0), 0)                    AS `Продажи шт. за последние 180 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_180_DAYS_UFO, 0), 0)               AS `Себестоимость с НДС с КСП за последние 180 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_90_DAYS_CFO, 0), 0)                     AS `Продажи шт. за последние 90 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_90_DAYS_CFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 90 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_90_DAYS_UFO, 0), 0)                     AS `Продажи шт. за последние 90 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_90_DAYS_UFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 90 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_60_DAYS_CFO, 0), 0)                     AS `Продажи шт. за последние 60 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_CFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_60_DAYS_UFO, 0), 0)                     AS `Продажи шт. за последние 60 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_60_DAYS_UFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 60 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_30_DAYS_CFO, 0), 0)                     AS `Продажи шт. за последние 30 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_CFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_30_DAYS_UFO, 0), 0)                     AS `Продажи шт. за последние 30 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_30_DAYS_UFO, 0), 0)                AS `Себестоимость с НДС с КСП за последние 30 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_7_DAYS_CFO, 0), 0)                      AS `Продажи шт. за последние 7 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_CFO, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BUY_BY_TD_LAST_7_DAYS_UFO, 0), 0)                      AS `Продажи шт. за последние 7 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_TD_LAST_7_DAYS_UFO, 0), 0)                 AS `Себестоимость с НДС с КСП за последние 7 дней (ТД) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BY_KP_DISTR_LAST_365_DAYS_CFO, 0), 0)                  AS `Продажи шт. за последние 365 дней (КП + Дистр) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_365_DAYS_CFO, 0), 0)         AS `Себестоимость с НДС с КСП за последние 365 дней (КП + Дистр) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BY_KP_DISTR_LAST_365_DAYS_UFO, 0), 0)                  AS `Продажи шт. за последние 365 дней (КП + Дистр) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_365_DAYS_UFO, 0), 0)         AS `Себестоимость с НДС с КСП за последние 365 дней (КП + Дистр) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BY_KP_DISTR_LAST_180_DAYS_CFO, 0), 0)                  AS `Продажи шт. за последние 180 дней (КП + Дистр) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_180_DAYS_CFO, 0), 0)         AS `Себестоимость с НДС с КСП за последние 180 дней (КП + Дистр) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BY_KP_DISTR_LAST_180_DAYS_UFO, 0), 0)                  AS `Продажи шт. за последние 180 дней (КП + Дистр) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_180_DAYS_UFO, 0), 0)         AS `Себестоимость с НДС с КСП за последние 180 дней (КП + Дистр) - ЮФО`,
    greatest(ifNull(SALES.AMOUNT_BY_KP_DISTR_LAST_90_DAYS_CFO, 0), 0)                   AS `Продажи шт. за последние 90 дней (КП + Дистр) - ЦФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_90_DAYS_CFO, 0), 0)          AS `Себестоимость с НДС с КСП за последние 90 дней (КП + Дистр) - ЦФО`,
    greatest(ifNull(SALES.AMOUNT_BY_KP_DISTR_LAST_90_DAYS_UFO, 0), 0)                   AS `Продажи шт. за последние 90 дней (КП + Дистр) - ЮФО`,
    greatest(ifNull(SALES.SUM_BUY_NDS_KSP_BY_KP_DISTR_LAST_90_DAYS_UFO, 0), 0)          AS `Себестоимость с НДС с КСП за последние 90 дней (КП + Дистр) - ЮФО`,
    /* Информация об остатках */
    ifNull(RESTS.SUM_AMOUNT_TOTAL_TODAY_CFO, 0)                                         AS `Сумма остатка в шт. на {date} - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_TOTAL_TODAY_UFO, 0)                                         AS `Сумма остатка в шт. на {date} - ЮФО`,
    ifNull(RESTS.SUM_NDS_TOTAL_TODAY_CFO, 0)                                            AS `Сумма остатка в руб. с НДС на {date} - ЦФО`,
    ifNull(RESTS.SUM_NDS_TOTAL_TODAY_UFO, 0)                                            AS `Сумма остатка в руб. с НДС на {date} - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_OMLUSH_TODAY_CFO, 0)                                 AS `Сумма остатка в шт. на {date} - ОМЛYЩ - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_OMLUSH_TODAY_UFO, 0)                                 AS `Сумма остатка в шт. на {date} - ОМЛYЩ - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_OMLUSH_TODAY_CFO, 0)                                    AS `Сумма остатка в руб. с НДС на {date} - ОМЛYЩ - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_OMLUSH_TODAY_UFO, 0)                                    AS `Сумма остатка в руб. с НДС на {date} - ОМЛYЩ - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_AZ_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - АЗ - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_AZ_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - АЗ - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_AZ_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - АЗ - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_AZ_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - АЗ - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_SANTENS_TODAY, 0)                                           AS `Сумма остатка в шт. на {date} - Сантенс`,
    ifNull(RESTS.SUM_NDS_SANTENS_TODAY, 0)                                              AS `Сумма остатка в руб. с НДС на {date} - Сантенс`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_6_TODAY_CFO, 0)                                      AS `Сумма остатка в шт. на {date} - буква О - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_6_TODAY_UFO, 0)                                      AS `Сумма остатка в шт. на {date} - буква О - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_6_TODAY_CFO, 0)                                         AS `Сумма остатка в руб. с НДС на {date} - буква О - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_6_TODAY_UFO, 0)                                         AS `Сумма остатка в руб. с НДС на {date} - буква О - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_11_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Ц - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_11_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Ц - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_11_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Ц - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_11_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Ц - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_13_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква М - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_13_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква М - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_13_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква М - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_13_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква М - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_29_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Л - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_29_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Л - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_29_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Л - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_29_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Л - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_32_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Д - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_32_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Д - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_32_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Д - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_32_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Д - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_38_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Й - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_38_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Й - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_38_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Й - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_38_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Й - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_44_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква И - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_44_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква И - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_44_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква И - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_44_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква И - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_70_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Y - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_70_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Y - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_70_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Y - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_70_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Y - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_72_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква I (ай) - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_72_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква I (ай) - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_72_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква I (ай) - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_72_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква I (ай) - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_76_TODAY_CFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Щ - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_76_TODAY_UFO, 0)                                     AS `Сумма остатка в шт. на {date} - буква Щ - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_76_TODAY_CFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Щ - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_76_TODAY_UFO, 0)                                        AS `Сумма остатка в руб. с НДС на {date} - буква Щ - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_7_25_27_TODAY_CFO, 0)                                AS `Сумма остатка в шт. на {date} - буквы (А, З, Е) - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_7_25_27_TODAY_UFO, 0)                                AS `Сумма остатка в шт. на {date} - буквы (А, З, Е) - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_7_25_27_TODAY_CFO, 0)                                   AS `Сумма остатка в руб. с НДС на {date} - буквы (А, З, Е) - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_7_25_27_TODAY_UFO, 0)                                   AS `Сумма остатка в руб. с НДС на {date} - буквы (А, З, Е) - ЮФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_26_31_TODAY_CFO, 0)                                  AS `Сумма остатка в шт. на {date} - буквы (Я, Ф) - ЦФО`,
    ifNull(RESTS.SUM_AMOUNT_GROUPS_26_31_TODAY_UFO, 0)                                  AS `Сумма остатка в шт. на {date} - буквы (Я, Ф) - ЮФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_26_31_TODAY_CFO, 0)                                     AS `Сумма остатка в руб. с НДС на {date} - буквы (Я, Ф) - ЦФО`,
    ifNull(RESTS.SUM_NDS_GROUPS_26_31_TODAY_UFO, 0)                                     AS `Сумма остатка в руб. с НДС на {date} - буквы (Я, Ф) - ЮФО`,
    /* Информация о ценах на рынке */
    ifNull(PRICE.PRICE_MIN_BY_PHARM_SM_CFO, 0)                                          AS `Цена ФармСМ на вчера - ЦФО`,
    ifNull(PRICE.PRICE_MIN_BY_PHARM_SM_UFO, 0)                                          AS `Цена ФармСМ на вчера - ЮФО`,
    ifNull(PRICE.PRICE_MIN_BY_ALL_CFO, 0)                                               AS `Цена минимальная на вчера - ЦФО`,
    ifNull(PRICE.PRICE_PROVIDERS_NAME_MIN_BY_ALL_CFO, '-')                              AS `Поставщик минимальной цены на вчера - ЦФО`,
    ifNull(PRICE.PRICE_MIN_BY_ALL_UFO, 0)                                               AS `Цена минимальная на вчера - ЮФО`,
    ifNull(PRICE.PRICE_PROVIDERS_NAME_MIN_BY_ALL_UFO, '-')                              AS `Поставщик минимальной цены на вчера - ЮФО`,
    /* Информация о буферах */
    BUFFERS.SUM_BUFFER_CFO                                                              AS `Буфер - ЦФО`,
    BUFFERS.SUM_BUFFER_UFO                                                              AS `Буфер - ЮФО`,
    /* Расширенная информация о симиларе */
    MEDS.VITAL_MED                                                                      AS `Признак ЖВ/не ЖВ`,
    MEDS.MNN                                                                            AS `МНН`,
    MEDS.GOODS_GROUP                                                                    AS `Товарная группа (ТГ)`,
    MEDS.GOODS_CATEGORY                                                                 AS `Товарная категория (ТК)`,
    MEDS.GOODS_SUBCATEGORY                                                              AS `Товарная подкатегория (ПК)`,
    MEDS.GOODS_TOP                                                                      AS `Топ 1000`,
    MEDS.ABCXYZ                                                                         AS `ABCXYZ`,
    MEDS.SEASONALITY                                                                    AS `Сезонность`,
    MEDS.STM                                                                            AS `СТМ`,
    MEDS.MIX_LOGISTIC                                                                   AS `Признак смешанной логистики`,
    MEDS.FIX_ROZN                                                                       AS `Закрепленный асс. ТД`,
    MEDS.GOODS_COM                                                                      AS `Признак коммерческого ассор-та - общий (ЦФО и/или ЮФО)`,
    MEDS.GOODS_COM_CFO                                                                  AS `Признак коммерческого ассор-та - ЦФО`,
    MEDS.GOODS_COM_UFO                                                                  AS `Признак коммерческого ассор-та - ЮФО`,
    MEDS.CHANNEL_OWNER_CFO                                                              AS `Канал сбыта - ЦФО`,
    MEDS.CHANNEL_OWNER_UFO                                                              AS `Канал сбыта - ЮФО`,
    MEDS.CONTRACT                                                                       AS `Законтрактованность`,
    MEDS.IS_DBL_BUF                                                                     AS `В проекте Двойной буфер на {date}`,
    /* Информация по заказам */
    PRCH_LISTS.COMMENTS_OUTZ                                                            AS `Комментарий ОУТЗ из АЛ`,
    PRCH_LISTS.SIGN_DEFECTURE                                                           AS `Признак дефектуры из АЛ`,
    PRCH_LISTS.EXP_DATE_DEFECTURE                                                       AS `Срок окончания дефектуры из АЛ`
/* Начинаем с SALES, т.к. в ней больше общий записей */
FROM MEDS
LEFT JOIN RESTS ON
    RESTS.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN PRICE ON
    PRICE.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN SALES ON
    SALES.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN PRCH_LISTS ON
    PRCH_LISTS.SIMILARS_CODE = MEDS.SIMILARS_CODE
LEFT JOIN BUFFERS ON
    BUFFERS.SIMILARS_CODE = MEDS.SIMILARS_CODE
ORDER BY
    MEDS.SIMILARS_CODE
'''  # noqa: E501


def add_new_columns(
        data: pd.DataFrame,
        date: datetime.date,
) -> pd.DataFrame:
    '''
    Добавляет колонки с формулами после колонки "Концерн"

    Параметры:
    data - DataFrame с данными
    date - для поиска нужных колонок

    Возвращает:
    DataFrame - готовый DataFrame с новыми колонками
    '''

    def column_name_to_letter(
            column_name: str,
    ) -> str:
        '''
        Принимает имя столбца, а возвращает его букву
        '''
        return get_column_letter(
            data.columns.get_loc(column_name) + 1,
        ) + '{row_index}'

    def add_column(
            name: str,
            formula: str,
            after_index: int,
    ) -> None:
        '''
        Добавляет столбец в DataFrame
        '''

        # Удаляем пробелы с переносами
        clean_formula = re.sub(
            pattern=r'\n\s+',
            repl=' ',
            string=str(formula) if not isinstance(formula, str) else formula,
        )
        data.insert(
            loc=after_index,
            column=name,
            # Удаляем лишние пробелы на переносах строк
            value=[
                clean_formula.format(row_index=row_index)
                for row_index in range(2, len(data.index) + 2)
            ],
        )
        if isinstance(formula, int) or isinstance(formula, float):
            data[name] = data[name].astype(
                dtype=type(formula),
                copy=False,
            )
        return after_index + 1

    # Вставляем данные после колонки "Концерн"
    column_index = len(data.columns)

    districts = ('ЮФО', 'ЦФО', 'общий',)
    # ---------------------------------
    # Эти колонки используются для всех
    # ---------------------------------
    for prefix in districts:
        # Считается отдельно для 2-Х регионов
        # и отдельно для общего + на 7/30/60 дней
        for days in ('7', '30', '60',):
            if prefix == 'общий':
                column_index = add_column(
                    name=f'Средние продажи в день за {days} дней - {prefix}',
                    formula='=ROUND(({kp} + {td} + {distr}) / {days}, 2)'.format(  # noqa: E501
                        days=days,
                        kp=column_name_to_letter(f'Продажи шт. за последние {days} дней (КП) - {prefix}'),  # noqa: E501
                        td=column_name_to_letter(f'Продажи шт. за последние {days} дней (ТД) - {prefix}'),  # noqa: E501
                        distr=column_name_to_letter(f'Продажи шт. за последние {days} дней (Дистр.) - ЦФО'),
                        # noqa: E501
                    ),
                    after_index=column_index,
                )
            elif prefix == 'ЮФО':
                column_index = add_column(
                    name=f'Средние продажи в день за {days} дней - {prefix}',
                    formula='''=ROUND(
                                    IF(
                                        {bufer_ufo} > 0,
                                        IF(
                                            OR({channel} = "Общий", {channel} = "Коммерция", {channel} = "Розница"),
                                            IF(
                                                {fix_rozn} > 0,
                                                {kp} + {td}{distr},
                                                {kp}{distr}
                                            ),
                                            0
                                        ),
                                        0 
                                    ) / {days},
                                    2
                                )
                            '''.format(  # noqa: E501
                        channel=column_name_to_letter(f'Канал сбыта - {prefix}'),  # noqa: E501
                        # mx_log=column_name_to_letter('Признак смешанной логистики'),  # noqa: E501
                        fix_rozn=column_name_to_letter('Закрепленный асс. ТД'),
                        days=days,
                        kp=column_name_to_letter(f'Продажи шт. за последние {days} дней (КП) - {prefix}'),  # noqa: E501
                        td=column_name_to_letter(f'Продажи шт. за последние {days} дней (ТД) - {prefix}'),  # noqa: E501
                        bufer_ufo=column_name_to_letter(f'Буфер - {prefix}'),
                        distr=' + ' + column_name_to_letter(
                            f'Продажи шт. за последние {days} дней (Дистр.) - ЦФО')  # noqa: E501
                        if prefix == 'ЦФО' else '',
                        stm=column_name_to_letter('СТМ'),
                    ),
                    after_index=column_index,
                )
            else:
                column_index = add_column(  # 7, 30, 60 для ЦФО
                    name=f'Средние продажи в день за {days} дней - {prefix}',
                    formula='''=ROUND(
                                    IF(
                                        {rests_letter_d} = 0,
                                        IF(
                                            {bufer_cfo} > 0,
                                            IF(
                                                OR({channel} = "Общий", {channel} = "Коммерция", {channel} = "Розница"),
                                                IF(
                                                    {fix_rozn} > 0,
                                                    {kp} + {td} + {distr},
                                                    {kp} + {distr}
                                                ),
                                                0
                                            ),
                                            0
                                        ),
                                        IF(
                                            ({costs_distr_ed_30} + {costs_distr_30}) = 0,
                                            IF(
                                                OR({channel} = "Общий", {channel} = "Коммерция", {channel} = "Розница"),
                                                IF(
                                                    {fix_rozn} > 0,
                                                    {kp} + {td} + {distr},
                                                    {kp} + {distr}
                                                ),
                                                0
                                            ),
                                            IF(
                                                {rests_letter_d} / ({costs_distr_ed_30} + {costs_distr_30}) >= 60,
                                                IF(
                                                    OR({channel} = "Общий", {channel} = "Коммерция", {channel} = "Розница"),
                                                    IF(
                                                        {fix_rozn} > 0,
                                                        {kp} + {td},
                                                        {kp}
                                                    ),
                                                    0
                                                ),
                                                IF(
                                                    OR({channel} = "Общий", {channel} = "Коммерция", {channel} = "Розница"),
                                                    IF(
                                                        {fix_rozn} > 0,
                                                        {kp} + {td} + {distr},
                                                        {kp} + {distr}
                                                    ),
                                                    0
                                                )
                                            )
                                        )
                                    ) / {days},
                                    2
                                )'''.format(
                        rests_letter_d=column_name_to_letter(
                            f'Сумма остатка в руб. с НДС на {date} - буква Д - {prefix}'),
                        costs_distr_ed_30=column_name_to_letter(
                            f'Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - для ЕД - {prefix}'),
                        costs_distr_30=column_name_to_letter(
                            f'Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - {prefix}'),
                        channel=column_name_to_letter(f'Канал сбыта - {prefix}'),
                        # С 07.04.25 условия со смешанн логистикой изменилось на условия с Закр асс ТД.
                        # mx_log=column_name_to_letter('Признак смешанной логистики'),
                        fix_rozn=column_name_to_letter('Закрепленный асс. ТД'),
                        days=days,
                        kp=column_name_to_letter(f'Продажи шт. за последние {days} дней (КП) - {prefix}'),
                        td=column_name_to_letter(f'Продажи шт. за последние {days} дней (ТД) - {prefix}'),
                        stm=column_name_to_letter('СТМ'),
                        distr=' + ' + column_name_to_letter(
                            f'Продажи шт. за последние {days} дней (Дистр.) - ЦФО') if prefix == 'ЦФО' else '',
                        bufer_cfo=column_name_to_letter(f'Буфер - {prefix}'),
                    ),
                    after_index=column_index,
                )
        column_index = add_column(
            name=f'Усреднёные продажи в день - {prefix}',
            formula='=ROUND(AVERAGE({avg_7}, {avg_30}, {avg_60}), 2)'.format(
                avg_7=column_name_to_letter(f'Средние продажи в день за 7 дней - {prefix}'),  # noqa: E501
                avg_30=column_name_to_letter(f'Средние продажи в день за 30 дней - {prefix}'),  # noqa: E501
                avg_60=column_name_to_letter(f'Средние продажи в день за 60 дней - {prefix}'),  # noqa: E501
            ),
            after_index=column_index,
        )
        if prefix == 'ЦФО':
            column_index = add_column(
                name=f'Остатки + товары в пути - {prefix}',
                formula=
                '''=IF(
                    {costs_distr_ed_30} + {costs_distr_30} = 0,
                    IF(
                        {rests_letter_d_count} = 0,
                        {rests}+{in_the_way},
                        ({rests} - {rests_letter_d_count})+{in_the_way}
                    ),
                    IF(
                        {rests_letter_d_count} / ({costs_distr_ed_30} + {costs_distr_30}) >= 60,
                        ({rests} - {rests_letter_d_count}) + {in_the_way},
                        {rests} + {in_the_way} 
                    )
                )'''
                .format(
                    rests_letter_d_count=column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Д - {prefix}'),
                    costs_distr_ed_30=column_name_to_letter(
                        f'Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - для ЕД - {prefix}'),
                    costs_distr_30=column_name_to_letter(
                        f'Себестоимость с НДС с КСП за последние 30 дней (Дистр.) - {prefix}'),
                    rests=column_name_to_letter(f'Сумма остатка в шт. на {date} - {prefix}'),  # noqa: E501
                    in_the_way=', '.join(
                        column_name_to_letter(f'Кол-во в пути на {dept} на {date}')
                        for dept in (
                            ['ЦС'] if prefix == 'ЦФО' else
                            ['РС'] if prefix == 'ЮФО' else
                            ['ЦС', 'РС']
                        )
                    )
                ),
                after_index=column_index,
            )
        else:
            column_index = add_column(
                name=f'Остатки + товары в пути - {prefix}',
                formula='=SUM({rests}, {in_the_way},)'.format(
                    rests=column_name_to_letter(f'Сумма остатка в шт. на {date} - {prefix}'),  # noqa: E501
                    in_the_way=', '.join(
                        column_name_to_letter(f'Кол-во в пути на {dept} на {date}')
                        for dept in (
                            ['ЦС'] if prefix == 'ЦФО' else
                            ['РС'] if prefix == 'ЮФО' else
                            ['ЦС', 'РС']
                        )
                    )
                ),
                after_index=column_index,
            )
        column_index = add_column(
            name=f'Оборачиваемость в днях - {prefix}',
            formula='=ROUND(IFERROR({rest_way} / {avg_sales}, 0), 2)'.format(
                rest_way=column_name_to_letter(f'Остатки + товары в пути - {prefix}'),  # noqa: E501
                avg_sales=column_name_to_letter(f'Усреднёные продажи в день - {prefix}'),  # noqa: E501
            ),
            after_index=column_index,
        )
        column_index = add_column(
            name=f'Себестоимость остатка - {prefix}',
            formula='=ROUND(IFERROR({rest_rub} / {rest_pcs}, 0), 2)'.format(
                rest_rub=column_name_to_letter(f'Сумма остатка в руб. с НДС на {date} - {prefix}'),  # noqa: E501
                rest_pcs=column_name_to_letter(f'Сумма остатка в шт. на {date} - {prefix}'),  # noqa: E501
            ),
            after_index=column_index,
        )
        column_index = add_column(
            name=f'Количество дней для заказа - {prefix}',
            formula=60,
            after_index=column_index,
        )
        column_index = add_column(
            name=f'Количество дней к заказу - {prefix}',
            formula='={count_days} - {turnover}'.format(
                count_days=column_name_to_letter(f'Количество дней для заказа - {prefix}'),  # noqa: E501
                turnover=column_name_to_letter(f'Оборачиваемость в днях - {prefix}'),  # noqa: E501
            ),
            after_index=column_index,
        )
        if prefix == 'общий':
            column_index = add_column(
                name=f'Заказ в шт. - {prefix}',
                formula='=MAX(ROUND({days_to_order} * {avg_sales}, 0), 0)'.format(  # noqa: E501
                    days_to_order=column_name_to_letter(f'Количество дней к заказу - {prefix}'),  # noqa: E501
                    avg_sales=column_name_to_letter(f'Усреднёные продажи в день - {prefix}'),  # noqa: E501
                ),
                after_index=column_index,
            )
        else:
            column_index = add_column(
                name=f'Заказ в шт. - {prefix}',
                formula='=MAX(ROUND({days_to_order} * {avg_sales}, 0), 0)'.format(  # noqa: E501
                    days_to_order=column_name_to_letter(f'Количество дней к заказу - {prefix}'),  # noqa: E501
                    avg_sales=column_name_to_letter(f'Усреднёные продажи в день - {prefix}'),  # noqa: E501
                ),
                after_index=column_index,
            )
        column_index = add_column(
            name=f'Заказ в рублях - {prefix}',
            formula='={order_in_pcs} * {rest_cost}'.format(
                order_in_pcs=column_name_to_letter(f'Заказ в шт. - {prefix}'),
                rest_cost=column_name_to_letter(f'Себестоимость остатка - {prefix}'),  # noqa: E501
            ),
            after_index=column_index,
        )
    for prefix in districts:
        if districts == 'общий':
            continue
        column_index = add_column(
            name=f'Скорость продаж (КП) - {prefix}',
            formula='=ROUND(AVERAGE({kp_30} / 30, {kp_7} / 7), 2)'.format(
                kp_30=column_name_to_letter(f'Продажи шт. без буквы М за последние 30 дней (КП) - {prefix}'),
                kp_7=column_name_to_letter(f'Продажи шт. без буквы М за последние 7 дней (КП) - {prefix}'),
            ),
            after_index=column_index,
        )
        if prefix == 'ЦФО':
            column_index = add_column(
                name=f'Скорость продаж (Дистр.) - {prefix}',
                formula='=ROUND(AVERAGE({distr_30} / 30, {distr_7} / 7), 2)'.format(  # noqa: E501
                    distr_30=column_name_to_letter(f'Продажи шт. без буквы М за последние 30 дней (Дистр.) - {prefix}'),
                    # noqa: E501
                    distr_7=column_name_to_letter(f'Продажи шт. без буквы М за последние 7 дней (Дистр.) - {prefix}'),
                    # noqa: E501
                ),
                after_index=column_index,
            )
        column_index = add_column(
            name=f'Скорость продаж (ТД) - {prefix}',
            formula='=ROUND(AVERAGE({td_30} / 30, {td_7} / 7), 2)'.format(
                td_30=column_name_to_letter(f'Продажи шт. за последние 30 дней (ТД) - {prefix}'),  # noqa: E501
                td_7=column_name_to_letter(f'Продажи шт. за последние 7 дней (ТД) - {prefix}'),  # noqa: E501
            ),
            after_index=column_index,
        )
        column_index = add_column(
            name=f'Скорость продаж общая - {prefix}',
            formula='=SUM({kp_speed}, {distr_speed}, {td_speed})'.format(
                kp_speed=column_name_to_letter(f'Скорость продаж (КП) - {prefix}'),  # noqa: E501
                distr_speed=column_name_to_letter('Скорость продаж (Дистр.) - ЦФО') if prefix == 'ЦФО' else '',
                # noqa: E501
                td_speed=column_name_to_letter(f'Скорость продаж (ТД) - {prefix}'),  # noqa: E501
            ),
            after_index=column_index,
        )
        column_index = add_column(
            name=f'Оборачиваемость - {prefix}',
            formula=f'''=ROUND(
                IFERROR(
                    SUM(
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква О - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Ц - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква М - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Л - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Д - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Й - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква И - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Y - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Щ - {prefix}')},
                    ) / SUM(
                        {column_name_to_letter(f'Скорость продаж (КП) - {prefix}')},
                        {column_name_to_letter('Скорость продаж (Дистр.) - ЦФО') if prefix == 'ЦФО' else ''}
                    ),
                    0
                ),
                2
            )
            ''',  # noqa: E501
            after_index=column_index,
        )
        column_index = add_column(
            name=f'Оборачиваемость Розница - {prefix}',
            formula=f'''=ROUND(
                IFERROR(
                    SUM(
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква О - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква М - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Л - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква И - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буква Щ - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буквы (А, З, Е) - {prefix}')},
                        {column_name_to_letter(f'Сумма остатка в шт. на {date} - буквы (Я, Ф) - {prefix}')},
                    ) / {column_name_to_letter(f'Скорость продаж (ТД) - {prefix}')},
                    0
                ),
                2
            )
            ''',
            after_index=column_index,
        )
    return data

def clean_trash_columns(
        data: pd.DataFrame,
) -> pd.DataFrame:
    '''
    Удаляет лишние столбцы.

    Возвращает:
    DataFrame
    '''

    not_empty_cols = (
        'SIMILARS_CODE (Код аналога)',
        'Наименование',
        'ИРИС код',
        'Концерн',
        'Кол-во постащиков',
        'Сумма кол-ва предложенных к продаже',
        'Признак ЖВ/не ЖВ',
        'МНН',
        'Товарная группа (ТГ)',
        'Товарная категория (ТК)',
        'Товарная подкатегория (ПК)',
        'Объем, см3',
        'Кол-во в упаковке',
        'Единица измерения',
        'Топ 1000',
        'ABCXYZ',
        'СТМ',
        'Признак смешанной логистики',
        'Признак коммерческого ассор-та',
        'Канал сбыта',
        'Законтрактованность',
        'В проекте Двойной буфер',
        'Сезонность',
    )
    return data.query(
        # Условие находит все пустые строки, и not(пустые строки)
        'not(%s)' % ' & '.join([
            # `{col}` == `{col}` - проверка на NaN, т.к. NaN != NaN
            '(`{col}` in [0, None] or `{col}` != `{col}`)'.format(
                col=col_name,
            ) for col_name in data.columns
            if not col_name.startswith(not_empty_cols)
        ])
    )

def fix_colummn_types(
        data: pd.DataFrame,
) -> pd.DataFrame:
    '''
    Устанавливаем тип данных
    '''
    float_columns = [
        'продаж',
        'себестоимость',
        'сумма',
        'кол-во',
        'объем',
        'оборачиваемость',
        'остатки',
        'цена',
    ]
    return data.astype(
        dtype={
            column_name: 'float'
            for column_name in data.columns
            if sum([col in column_name.lower() for col in float_columns])
        },
        copy=False,
    )

def add_style_for_file(
        writer: pd.ExcelWriter,
        set_color_after: Union[int, None] = None,
        create_smart_table: bool = False,
) -> None:
    '''
    Добавляем стиль для файла, закрепляем верхние строки,
    форматируем под таблицу, ширину столбцов

    Параметры:
    * writer - объект для записи эексльки от openpyxl
    * set_color_after - номер столбца, после которого будут
        закрашены столбцы (None - не будут закарышены)
    * create_smart_table - создавать умную таблицу [будет удалено]
    '''
    worksheet: Worksheet = writer.sheets['Данные']
    if create_smart_table:
        table = Table(
            displayName="Данные",
            ref="A1:%s%s" % (
                get_column_letter(worksheet.max_column),
                str(worksheet.max_row),
            ),
            tableStyleInfo=TableStyleInfo(
                name="TableStyleLight1",
                showRowStripes=True,
            )
        )
        worksheet.add_table(table)
    else:
        # Фиксируем первую колонку (симилар) и первую строку (header)
        worksheet.freeze_panes = worksheet['B2']
        worksheet.auto_filter.ref = worksheet.dimensions
    # Улучшаем читабельность
    # Включаем перенос строк + позиционирование текста
    for index, cell in enumerate(worksheet['1']):
        cell.alignment = Alignment(
            wrap_text=True,
            horizontal="center",
            vertical="top",
        )
        # Добавляем выделение цветом для формулярных колонок
        if set_color_after is not None and index >= set_color_after:
            cell.fill = PatternFill(
                start_color='D8E4BC',
                end_color='D8E4BC',
                fill_type='solid',
            )

def save_to_disk(
        file_name: str,
        data: pd.DataFrame,
        destination_path: str,
        date: datetime.date,
        crate_backup: bool = True,
        color_columns_after: Union[int, None] = None,
) -> None:
    '''
    Сохраняет данные в указанную диекторию.

    Параметры:
    * file_name - наименование файла без разширения. В конце добавится дата
    * data - DataFrame с данными
    * destination_path - путь к папке
    * date - дата для постфикса
    * crate_backup - создавать бекап или нет
    * float_columns - список наименований столбцов, которые являются
    float, т.к. иначе excel нарисует типа "там число, но не число"
    * color_columns_after - после какой колонки установить
    бекграунд для заголовков
    '''

    file_name = f'{file_name} {date}.xlsx'
    file_path = os.path.join(
        destination_path,
        file_name,
    )
    try:
        writer = pd.ExcelWriter(
            path=file_path,
            engine='openpyxl',
        )
        data.to_excel(
            excel_writer=writer,
            sheet_name='Данные',
            merge_cells=False,
            index=False,
        )
        if color_columns_after is not None:
            add_style_for_file(
                writer,
                set_color_after=color_columns_after,
            )
        writer.close()
    except PermissionError:
        raise PermissionError(
            'Не удалось записать файл %s, нет прав доступа. '
            'Закройте файл, и попробуйте еще раз' % file_path
        )
    if crate_backup:
        # Делаем бекап,
        backup_folder = os.path.join(
            os.path.split(destination_path)[0],
            '%s backup' % os.path.split(destination_path)[1],
        )
        if not os.path.exists(backup_folder):
            os.mkdir(backup_folder)
        shutil.copy(
            file_path,
            os.path.join(
                backup_folder,
                file_name,
            ),
        )

def get_data(
        query: str,
        date: datetime.date,
        destination_path: str,
        file_name: str,
        crate_backup: bool = True,
        with_formulas_1: bool = False,
) -> None:
    '''
    ### Аргументы:
    * query - запрос для формирования данных
    * date - дата, на которую будет сформирован отчет
    * destination_path - директория для сохранения файлов excel
    * file_name - наименование файла без разширения. В конце добавится дата
    * crate_backup - создавать бекап (да/нет)
    '''
    if os.name == 'nt':
        client: Client = Client(
            host='clickhouse',
            user='USER',
            password='PASS',
        )
    else:
        client: Client = ClickHouseHook(
            clickhouse_conn_id='clickhouse',
        ).get_conn()

    data, columns = client.execute(
        query=query.format(date=date),
        columnar=True,
        with_column_types=True,
    )
    columns = [name for name, _ in columns]
    data = pd.DataFrame(
        data={col: d for d, col in zip(data, columns)},
        columns=columns,
    )
    data = fix_colummn_types(data)
    data = clean_trash_columns(data)

    total_columns = len(data.columns)
    if with_formulas_1:
        data = add_new_columns(
            data=data,
            date=date,
        )
    save_to_disk(
        data=data,
        date=date,
        destination_path=destination_path,
        crate_backup=crate_backup,
        file_name=file_name,
        color_columns_after=total_columns,
    )

if os.name == 'nt':
    get_data(
        query=GET_DATA_QUERY,
        date=datetime.date.today(),
        destination_path='../opt_create_luv_file\\',
        crate_backup=False,
        file_name='Для ЛВЮ общий',
        with_formulas_1=True,
    )
    get_data(
        query=GET_DATA_QUERY_2,
        date=datetime.date.today(),
        destination_path='../opt_create_luv_file\\',
        crate_backup=False,
        file_name='Добрынина общий',
        with_formulas_1=False,
    )
else:
    from airflow import DAG
    from airflow.providers.standard.operators.python import PythonOperator
    from airflow_clickhouse_plugin.hooks.clickhouse import ClickHouseHook

    with DAG(
            dag_id='CREATE_DELIVERIS_SALES_RESTS_REPORT',
            schedule_interval='00 06 * * *',
            start_date=datetime.datetime(2024, 2, 20),
            tags=['..'],
            catchup=False,
            default_args=dict(
                owner='Vasilchenko_N',
                email='dag@dag.ru',
                email_on_failure=True,
                depends_on_past=False,
                retries=0,
                retry_delay=datetime.timedelta(minutes=10),
            ),
    ) as dag:

        task_FILE_1 = PythonOperator(
            task_id='task_1',
            python_callable=get_data,
            op_kwargs=dict(
                query=GET_DATA_QUERY,
                date=datetime.date.today(),
                destination_path='airflow_files/file',
                crate_backup=True,
                with_formulas_1=True,
                file_name='общий_v1',
            ),
        )
        task_FILE_2 = PythonOperator(
            task_id='task_2',
            python_callable=get_data,
            op_kwargs=dict(
                query=GET_DATA_QUERY_2,
                date=datetime.date.today(),
                destination_path='/airflow_files/file',
                crate_backup=True,
                with_formulas_1=False,
                file_name='общий_2',
            ),
        )

        task_FILE_1 >> task_FILE_2