-- 英国站，2011 年前 11 个完整自然月。统计正向开票额，不是扣除退货后的净收入。
-- 金额为千分之一英镑，先求和，输出时再转换为英镑。
CREATE VIEW scope AS
SELECT * FROM lines
WHERE country='United Kingdom' AND month >= '2011-01' AND month < '2011-12';

-- 同一张发票可以包含多条商品记录，先把粒度从明细变为订单。
CREATE VIEW orders AS
SELECT month, invoice, SUM(qty * price_m) AS amount_m, COUNT(*) AS n_lines
FROM scope
WHERE invoice <> '' AND UPPER(invoice) NOT LIKE 'C%' AND qty > 0 AND price_m > 0
GROUP BY month, invoice;

-- 已经一行一单，此处 COUNT(*) 才等于订单数。
CREATE VIEW monthly AS
SELECT month, COUNT(*) AS n_orders, SUM(amount_m) AS sales_m,
       AVG(amount_m) AS aov_m, MAX(amount_m) AS largest_m, SUM(n_lines) AS valid_lines
FROM orders GROUP BY month;

-- 压力测试：每月各去掉一笔最大订单，检查结论是否改变。不是正式口径。
CREATE VIEW comparison AS
SELECT month, n_orders - 1 AS trimmed_orders, sales_m - largest_m AS trimmed_m,
       (sales_m - largest_m) * 1.0 / NULLIF(n_orders - 1,0) AS trimmed_aov_m
FROM monthly;
