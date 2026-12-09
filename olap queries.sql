DROP TABLE IF EXISTS rca_pdp_trend;
DROP TABLE IF EXISTS rca_pdp_trend_all;
 
CREATE TABLE rca_pdp_trend
SELECT * FROM rb_pdp_week
WHERE DATE(created_on) BETWEEN '2026-07-16' AND '2026-07-17';

#osa_remark <> 'DELISTED'

CREATE TABLE rca_pdp_trend_all
SELECT a.DATE, a.Platform_id, a.Platform, a.Location_id, a.Location, a.Brand_id, a.Brand
, a.Category, a.Sub_Category, a.MSL, a.Comp_flag, a.Web_Pid, a.Product, a.URL
, a.Weight,a.Price_range 	
, CASE WHEN a.neno_osa = 0 THEN 'None' ELSE a.Reseller END AS Reseller_Name	
, a.buy_box_neno_osa, a.neno_osa, a.deno_osa, a.listing_percent , a.MRP, a.Selling_Price, a.Discount, a.Rating	
FROM (SELECT	
	DATE(a.created_on) AS DATE
	, a.pf_id AS Platform_id
	, a.platform_name AS Platform
	, '1' AS Location_id
	, a.location_name AS Location
	, b.brand_id AS Brand_id
	, b.brand_name AS Brand
	, b.brand_category AS Category
	, b.sub_category AS Sub_Category
	, b.msl AS MSL
	, b.is_competitor AS Comp_flag
	, a.web_pid AS Web_Pid
	, b.sku_name AS Product
	, b.sku_qty AS Weight
	, b.price_range AS Price_range
	, b.page_url AS URL
	, CASE WHEN a.reseller_name_crawl LIKE '%SUPERWELL%' THEN 'SUPERWELL' 
	  ELSE MAX(a.reseller_name_crawl) END AS Reseller
	, SUM(CASE WHEN a.osa =  1 AND a.reseller_name_crawl LIKE '%SUPERWELL%' THEN 1 
	  ELSE 0 END)AS buy_box_neno_osa
	, SUM(a.osa)AS neno_osa
	, COUNT(a.osa) AS deno_osa
	, ROUND((SUM(CASE WHEN osa_remark IN ('OOS', 'INSTOCK') THEN 1 ELSE 0 END) / COUNT(*)) * 100,2) AS listing_percent
	, AVG(CASE WHEN a.osa = 1 THEN a.price_rp END) AS MRP
	, AVG(CASE WHEN a.osa = 1 THEN a.price_sp END) AS Selling_Price
	, AVG(CASE WHEN a.osa = 1 THEN a.price_variation END) AS Discount
	, MAX(a.pdp_rating_value) AS Rating
	FROM rca_pdp_trend a
	LEFT JOIN rb_sku_platform b
	ON a.pf_id = b.pf_id AND a.web_pid = b.web_pid
	GROUP BY 1,2,3,4,5,6,7,8,9,10,11,12) a;

################################# Final OLAP #################################

DELETE FROM rca_pdp_olap
WHERE DATE(DATE) BETWEEN '2026-07-16' AND '2026-07-17';
 
#create table rca_pdp_olap
INSERT INTO rca_pdp_olap
SELECT * FROM rca_pdp_trend_all;
 
DROP TABLE IF EXISTS rca_pdp_trend;
DROP TABLE IF EXISTS rca_pdp_trend_all;