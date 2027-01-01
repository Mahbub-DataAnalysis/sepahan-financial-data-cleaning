-- =====================================================================
-- کنترل‌های کیفیت روی SepahanDB (همه باید diff = 0 بدهند)
-- مقایسه‌ی اسم ردیف‌ها بدون فاصله و نیم‌فاصله انجام می‌شود (NCHAR(8204) = نیم‌فاصله)
-- =====================================================================
USE SepahanDB;
GO

-- کنترل ۱: ترازنامه (دارایی‌ها = بدهی‌ها + حقوق مالکانه)، سه سال
SELECT [year],
       SUM(CASE WHEN k = N'جمعداراییها'     THEN value END) AS assets,
       SUM(CASE WHEN k = N'جمعبدهیها'       THEN value END) AS liabilities,
       SUM(CASE WHEN k = N'جمعحقوقمالکانه'  THEN value END) AS equity,
       SUM(CASE WHEN k = N'جمعداراییها'     THEN value END)
     - SUM(CASE WHEN k = N'جمعبدهیها'       THEN value END)
     - SUM(CASE WHEN k = N'جمعحقوقمالکانه'  THEN value END) AS diff
FROM (
    SELECT [year], value,
           REPLACE(REPLACE(item, N' ', N''), NCHAR(8204), N'') AS k
    FROM dbo.fin_long
    WHERE statement = 'balance'
) AS x
GROUP BY [year]
ORDER BY [year] DESC;
GO

-- کنترل ۲: سود ناخالص (درآمد + بهای تمام‌شده = سود ناخالص؛ بها منفی ذخیره شده است)
SELECT [year],
       SUM(CASE WHEN k = N'درآمدهایعملیاتی'              THEN value END) AS revenue,
       SUM(CASE WHEN k = N'بهایتمامشدهدرآمدهایعملیاتی'   THEN value END) AS cogs,
       SUM(CASE WHEN k = N'سود(زیان)ناخالص'              THEN value END) AS gross_profit,
       SUM(CASE WHEN k = N'درآمدهایعملیاتی'              THEN value END)
     + SUM(CASE WHEN k = N'بهایتمامشدهدرآمدهایعملیاتی'   THEN value END)
     - SUM(CASE WHEN k = N'سود(زیان)ناخالص'              THEN value END) AS diff
FROM (
    SELECT [year], value,
           REPLACE(REPLACE(item, N' ', N''), NCHAR(8204), N'') AS k
    FROM dbo.fin_long
    WHERE statement = 'income'
) AS x
GROUP BY [year]
ORDER BY [year] DESC;
GO

-- کنترل ۳: مانده‌ی نقد (جریان نقد = ترازنامه، و ابتدا + تغییر + ارز = پایان)
WITH t AS (
    SELECT [year],
           SUM(CASE WHEN statement = 'cashflow' AND k = N'ماندهموجودینقددرپایانسال'      THEN value END) AS cash_end_cf,
           SUM(CASE WHEN statement = 'balance'  AND k = N'موجودینقد'                      THEN value END) AS cash_bs,
           SUM(CASE WHEN statement = 'cashflow' AND k = N'ماندهموجودینقددرابتدایسال'      THEN value END) AS cash_begin,
           SUM(CASE WHEN statement = 'cashflow' AND k = N'خالصافزایش(کاهش)درموجودینقد'    THEN value END) AS net_change,
           SUM(CASE WHEN statement = 'cashflow' AND k = N'تاثیرتغییراتنرخارز'             THEN value END) AS fx
    FROM (
        SELECT statement, [year], value,
               REPLACE(REPLACE(item, N' ', N''), NCHAR(8204), N'') AS k
        FROM dbo.fin_long
        WHERE statement IN ('cashflow', 'balance')
    ) AS x
    GROUP BY [year]
)
SELECT [year], cash_end_cf, cash_bs, cash_begin, net_change, fx,
       cash_end_cf - cash_bs                      AS diff_balance,
       cash_begin + net_change + fx - cash_end_cf AS diff_roll
FROM t
WHERE [year] IN (1404, 1403)
ORDER BY [year] DESC;
GO

-- کنترل ۴: جمع فروش محصولات ۱۴۰۴ برابر درآمد عملیاتی (۳۶۵۸۲۰۹۴)
SELECT SUM(sales_amount_1404) AS total_sales_1404
FROM dbo.fin_products
WHERE is_total = 0;
GO
