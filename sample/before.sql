-- 顧客一覧の取得
/* 作成: 2026/12/01
   更新: 2026/12/10 */
SELECT
	c.customer_id,
	c.name
FROM customer c
WHERE c.status = '1'
ORDER BY c.customer_id;
