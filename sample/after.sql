-- 顧客一覧の取得
/* 作成: 2026/12/01
   更新: 2026/12/18 */
SELECT
	c.customer_id,
	c.name,
	c.email
FROM customer c
WHERE c.status IN ('1', '2')
ORDER BY c.customer_id;
