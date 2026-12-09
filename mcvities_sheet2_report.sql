SELECT
    platform_name AS Platform,

    CASE 
        WHEN brand_name = "McVitie's" THEN 'pladis'
        ELSE brand_name
    END AS Brand,

    /* ================= Cookies ================= */
    ROUND(
        AVG(CASE 
            WHEN brand_category_name = 'Cookies' THEN osa 
        END) * 100, 2
    ) AS Cookies_OSA,

    ROUND(
        AVG(CASE 
            WHEN brand_category_name = 'Cookies' AND osa = 1 
            THEN price_sp 
        END), 2
    ) AS Cookies_AvgPrice_INR,

    ROUND(
        AVG(CASE 
            WHEN brand_category_name = 'Cookies' AND osa = 1 
            THEN price_variation 
        END), 2
    ) AS Cookies_AvgDiscount,

    /* =========== Digestive / Health ============ */
    ROUND(
        AVG(CASE 
            WHEN brand_category_name = 'Healthy-digestive' THEN osa 
        END) * 100, 2
    ) AS Digestive_OSA,

    ROUND(
        AVG(CASE 
            WHEN brand_category_name = 'Healthy-digestive' AND osa = 1 
            THEN price_sp 
        END), 2
    ) AS Digestive_AvgPrice_INR,

    ROUND(
        AVG(CASE 
            WHEN brand_category_name = 'Healthy-digestive' AND osa = 1 
            THEN price_variation 
        END), 2
    ) AS Digestive_AvgDiscount

FROM rb_pdp_month
where DATE(created_on) >= CURDATE() - INTERVAL 23 DAY
  AND brand_category_name IN ('Cookies', 'Healthy-digestive')
  AND brand_name IN (
        "McVitie's",
        'pladis',
        'Britannia',
        'Parle',
        'Sunfeast',
        'Cremica',
        'Unibic'
  )

GROUP BY
    platform_name,
    CASE 
        WHEN brand_name = "McVitie's" THEN 'pladis'
        ELSE brand_name
    END

/* ---------- BRAND SEQUENCE (Excel match) ---------- */
ORDER BY
    platform_name,
    FIELD(
        CASE 
            WHEN brand_name = "McVitie's" THEN 'pladis'
            ELSE brand_name
        END,
        'pladis',
        'Britannia',
        'Parle',
        'Sunfeast',
        'Cremica',
        'Unibic'
    );
