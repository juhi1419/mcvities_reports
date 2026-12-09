
DROP TABLE IF EXISTS rb_pdp_week_3day;

CREATE TABLE rb_pdp_week_3day

SELECT * FROM rb_pdp_week WHERE DATE(created_on) BETWEEN '2026-07-15' AND '2026-07-17';
 
DROP TABLE IF EXISTS rb_pdp_week_3day_calculation;

CREATE TABLE rb_pdp_week_3day_calculation

SELECT  

    p.platform_name, 

    p.location_name, 

    p.pincode, 

    #rld.location_store_id AS "Place_ID",

    p.pincode_area AS "Area_Name",

    p.brand_name, 

    s.brand_category AS Category,

	CASE WHEN p.osa = 1 AND p.inventory = 0 THEN 1 ELSE 0

	END AS is_virtual_inventory,

    s.msl, 

    p.web_pid, 

    p.pdp_page_url, 

    p.pdp_image_url, 

    p.rb_code, 

    p.osa, 

    p.osa_remark, 

    p.price_rp, 

    p.price_sp, 

    p.price_variation,

    s.sku_name AS pdp_title_value, 

    DATE(p.created_on) AS DATE,   -- ✅ keep raw to use index

    s.sku_qty AS gram, 

    s.sku_name AS Product, 

    p.merchant_name AS Merchant_Name,

    s.item_code, 

    s.pantry_code AS Spin_Id,

    s.group_id AS Premium,

    CASE

        WHEN p.osa = 0 THEN 0

        WHEN p.platform_name IN ("Zepto","Instamart","Blinkit") THEN p.inventory

    END AS Inventory,

    p.location_id

FROM rb_pdp_week_3day p

LEFT JOIN rb_sku_platform s

ON p.web_pid = s.web_pid AND p.pf_id = s.pf_id;
 
 
DROP TABLE IF EXISTS rca_raw_download_data;

CREATE TABLE rca_raw_download_data

SELECT a.* 

, CONCAT(b.location_id,b.pincode) AS "Place_ID" 

, b.store_first_seen AS store_first_seen

FROM rb_pdp_week_3day_calculation a

LEFT JOIN rb_location_darkstore b

ON a.location_id = b.location_id

WHERE b.status = 1;
 
DROP TABLE IF EXISTS rb_pdp_week_3day;

DROP TABLE IF EXISTS rb_pdp_week_3day_calculation;