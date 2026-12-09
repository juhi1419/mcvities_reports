SELECT
    CASE
        /* ---------- BLINKIT (pf_id = 2) ---------- */
        WHEN pf_id = 2 AND web_pid = 302515 THEN 'Digs 448g'
        WHEN pf_id = 2 AND web_pid = 94055  THEN 'Digs 959.1g'
        WHEN pf_id = 2 AND web_pid = 17312  THEN 'Digs 108g'
        WHEN pf_id = 2 AND web_pid = 549839 THEN 'Coconut 528g'
        WHEN pf_id = 2 AND web_pid = 499909 THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 2 AND web_pid = 499910 THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 2 AND web_pid = 669066 THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 2 AND web_pid = 676188 THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 2 AND web_pid = 712353 THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 2 AND web_pid = 549838 THEN 'Cashew Almond 560g'

        /* ---------- ZEPTO (pf_id = 3) ---------- */
        WHEN pf_id = 3 AND web_pid = 'fb6c2b19-2b03-4346-927d-9b70e4c074a3' THEN 'Digs 448g'
        WHEN pf_id = 3 AND web_pid = 'b004a8a7-269a-4d4a-91bc-046ff039d3e8' THEN 'Digs 959.1g'
        WHEN pf_id = 3 AND web_pid = '5b782f7d-3a17-43d3-881f-453cbabc2a9f' THEN 'Digs 108g'
        WHEN pf_id = 3 AND web_pid = '54e4bd42-1d33-4d47-a0dc-3d396888ac9a' THEN 'Coconut 528g'
        WHEN pf_id = 3 AND web_pid = '663e52cc-e7f9-485a-bae9-64bfacf3edc1' THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 3 AND web_pid = 'bc3b754a-7793-44c2-8edf-247b1b44d6e5' THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 3 AND web_pid = '3cb36fb0-18eb-41de-b1f4-3f8863dd271d' THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 3 AND web_pid = 'b317cbc9-7074-4c6c-9091-8fd1a612f4dd' THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 3 AND web_pid = '189edcaf-807e-4401-8ff4-111144a39b59' THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 3 AND web_pid = 'f32068d9-c9b8-4d37-b80d-e6cb36d7b975' THEN 'Cashew Almond 560g'

        /* ---------- INSTAMART (pf_id = 4) ---------- */
        WHEN pf_id = 4 AND web_pid = 'TRA4BJEACL' THEN 'Digs 448g'
        WHEN pf_id = 4 AND web_pid = 'JD3BU3QLZR' THEN 'Digs 959.1g'
        WHEN pf_id = 4 AND web_pid = '16EB17CPW9' THEN 'Digs 108g'
        WHEN pf_id = 4 AND web_pid = '8OCRK6TG0G' THEN 'Coconut 528g'
        WHEN pf_id = 4 AND web_pid = 'PDXN0NWNU4' THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 4 AND web_pid = '9729N0ZMJY' THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 4 AND web_pid = 'JW4SC2UIU9' THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 4 AND web_pid = 'SBPQ0WUDMW' THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 4 AND web_pid = 'EAL7CK463W' THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 4 AND web_pid = '9DLMWQFZBS' THEN 'Cashew Almond 560g'

        /* ---------- BIGBASKET (pf_id = 5) ---------- */
        WHEN pf_id = 5 AND web_pid = 40056216 THEN 'Digs 448g'
        WHEN pf_id = 5 AND web_pid = 40056215 THEN 'Digs 959.1g'
        WHEN pf_id = 5 AND web_pid = 100500640 THEN 'Digs 108g'
        WHEN pf_id = 5 AND web_pid = 40326854 THEN 'Coconut 528g'
        WHEN pf_id = 5 AND web_pid = 40225407 THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 5 AND web_pid = 40279439 THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 5 AND web_pid = 40355529 THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 5 AND web_pid = 40355530 THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 5 AND web_pid = 40359227 THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 5 AND web_pid = 40326853 THEN 'Cashew Almond 560g'
    END AS product_name,

    pf_id,
    web_pid,

    COUNT(
        DISTINCT CASE
            WHEN pf_id in (2,3) THEN CONCAT(pincode,'_',merchant_name)
            WHEN pf_id IN (4,5) THEN pincode
        END
    ) AS total_darkstore_count,

    COUNT(
        DISTINCT CASE
            WHEN osa_remark IN ('OOS','INSTOCK')
            THEN CONCAT(pincode,'_',merchant_name)
        END
    ) AS listing_count,

    COUNT(
        DISTINCT CASE
            WHEN osa_remark = 'INSTOCK'
            THEN CONCAT(pincode,'_',merchant_name)
        END
    ) AS availability_count,

    ROUND(
        COUNT(DISTINCT CASE
            WHEN osa_remark = 'INSTOCK'
            THEN CONCAT(pincode,'_',merchant_name)
        END) * 100.0
        /
        COUNT(DISTINCT CASE
            WHEN osa_remark IN ('OOS','INSTOCK')
            THEN CONCAT(pincode,'_',merchant_name)
        END),
        2
    ) AS availability_percentage

FROM rb_pdp_month
WHERE DATE(created_on) = CURDATE() - INTERVAL 1 DAY
  AND (
        (pf_id = 2 AND web_pid IN (302515,94055,17312,549839,499909,499910,669066,676188,712353,549838))
     OR (pf_id = 3 AND web_pid IN (
            'fb6c2b19-2b03-4346-927d-9b70e4c074a3',
            'b004a8a7-269a-4d4a-91bc-046ff039d3e8',
            '5b782f7d-3a17-43d3-881f-453cbabc2a9f',
            '54e4bd42-1d33-4d47-a0dc-3d396888ac9a',
            '663e52cc-e7f9-485a-bae9-64bfacf3edc1',
            'bc3b754a-7793-44c2-8edf-247b1b44d6e5',
            '3cb36fb0-18eb-41de-b1f4-3f8863dd271d',
            'b317cbc9-7074-4c6c-9091-8fd1a612f4dd',
            '189edcaf-807e-4401-8ff4-111144a39b59',
            'f32068d9-c9b8-4d37-b80d-e6cb36d7b975'
        ))
     OR (pf_id = 4 AND web_pid IN (
            'TRA4BJEACL','JD3BU3QLZR','16EB17CPW9','8OCRK6TG0G','PDXN0NWNU4',
            '9729N0ZMJY','JW4SC2UIU9','SBPQ0WUDMW','EAL7CK463W','9DLMWQFZBS'
        ))
     OR (pf_id = 5 AND web_pid IN (
            40056216,40056215,100500640,40326854,40225407,
            40279439,40355529,40355530,40359227,40326853
        ))
      )
GROUP BY pf_id, web_pid
ORDER BY pf_id, product_name;






SELECT
    CASE
        /* ---------- PLATFORM 4 ---------- */
        WHEN pf_id = 4 AND web_pid = 'TRA4BJEACL' THEN 'Digs 448g'
        WHEN pf_id = 4 AND web_pid = 'JD3BU3QLZR' THEN 'Digs 959.1g'
        WHEN pf_id = 4 AND web_pid = '16EB17CPW9' THEN 'Digs 108g'
        WHEN pf_id = 4 AND web_pid = '8OCRK6TG0G' THEN 'Coconut 528g'
        WHEN pf_id = 4 AND web_pid = 'PDXN0NWNU4' THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 4 AND web_pid = '9729N0ZMJY' THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 4 AND web_pid = 'JW4SC2UIU9' THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 4 AND web_pid = 'SBPQ0WUDMW' THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 4 AND web_pid = 'EAL7CK463W' THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 4 AND web_pid = '9DLMWQFZBS' THEN 'Cashew Almond 560g'

        /* ---------- PLATFORM 5 ---------- */
        WHEN pf_id = 5 AND web_pid = 40056216  THEN 'Digs 448g'
        WHEN pf_id = 5 AND web_pid = 40056215  THEN 'Digs 959.1g'
        WHEN pf_id = 5 AND web_pid = 100500640 THEN 'Digs 108g'
        WHEN pf_id = 5 AND web_pid = 40326854  THEN 'Coconut 528g'
        WHEN pf_id = 5 AND web_pid = 40225407  THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 5 AND web_pid = 40279439  THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 5 AND web_pid = 40355529  THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 5 AND web_pid = 40355530  THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 5 AND web_pid = 40359227  THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 5 AND web_pid = 40326853  THEN 'Cashew Almond 560g'
    END AS product_name,

    pf_id,
    web_pid,

    /* Darkstore count = pincode */
    COUNT(DISTINCT pincode) AS total_darkstore_count,

    COUNT(
        DISTINCT CASE
            WHEN osa_remark IN ('OOS','INSTOCK')
            THEN pincode
        END
    ) AS listing_count,

    COUNT(
        DISTINCT CASE
            WHEN osa_remark = 'INSTOCK'
            THEN pincode
        END
    ) AS availability_count,

    ROUND(
        COUNT(DISTINCT CASE
            WHEN osa_remark = 'INSTOCK'
            THEN pincode
        END) * 100.0
        /
        COUNT(DISTINCT CASE
            WHEN osa_remark IN ('OOS','INSTOCK')
            THEN pincode
        END),
        2
    ) AS availability_percentage

FROM rb_pdp_month
WHERE DATE(created_on) = CURDATE() - INTERVAL 1 DAY
  AND pf_id IN (4,5)
  AND (
        (pf_id = 4 AND web_pid IN (
            'TRA4BJEACL','JD3BU3QLZR','16EB17CPW9','8OCRK6TG0G',
            'PDXN0NWNU4','9729N0ZMJY','JW4SC2UIU9','SBPQ0WUDMW',
            'EAL7CK463W','9DLMWQFZBS'
        ))
        OR
        (pf_id = 5 AND web_pid IN (
            40056216,40056215,100500640,40326854,40225407,
            40279439,40355529,40355530,40359227,40326853
        ))
      )
GROUP BY pf_id, web_pid
ORDER BY pf_id, product_name;


