-- SQLite KPI and report queries. Run with: sqlite3 northwind.db < sql/kpis.sql
.headers on
.mode column

-- Core KPIs: order grain is one order per row in this project sample.
SELECT 'Total revenue' AS kpi, ROUND(SUM(revenue), 2) AS value FROM orders
UNION ALL SELECT 'Order count', COUNT(*) FROM orders
UNION ALL SELECT 'Distinct customers', COUNT(DISTINCT customer_id) FROM orders
UNION ALL SELECT 'Average order value', ROUND(AVG(revenue), 2) FROM orders
UNION ALL SELECT 'Median order value', ROUND(AVG(revenue), 2)
FROM (
  SELECT revenue FROM orders ORDER BY revenue
  LIMIT 2 - (SELECT COUNT(*) FROM orders) % 2
  OFFSET (SELECT (COUNT(*) - 1) / 2 FROM orders)
);

SELECT ship_region, ROUND(SUM(revenue), 2) AS revenue
FROM orders GROUP BY ship_region ORDER BY revenue DESC;

SELECT quarter, ROUND(SUM(revenue), 2) AS revenue
FROM orders GROUP BY quarter ORDER BY quarter;

SELECT product_id, MAX(category) AS category, ROUND(SUM(revenue), 2) AS revenue
FROM orders GROUP BY product_id ORDER BY revenue DESC LIMIT 10;
