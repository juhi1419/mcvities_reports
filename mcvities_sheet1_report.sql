SELECT
    pf_id,

    /* -------- MTD -------- */
    ROUND(
        SUM(
            CASE
                WHEN created_on BETWEEN '2026-01-01' AND '2026-01-27'
                     AND osa_remark = 'INSTOCK'
                THEN 1 ELSE 0
            END
        )
        /
        COUNT(
            CASE
                WHEN created_on BETWEEN '2026-01-01' AND '2026-01-27'
                     AND osa_remark IN ('INSTOCK','OOS','DELISTED')
                THEN 1
            END
        ),
        4
    ) AS osa_mtd,

    /* -------- LSMD -------- */
    ROUND(
        SUM(
            CASE
                WHEN created_on BETWEEN '2025-12-01' AND '2025-12-27'
                     AND osa_remark = 'INSTOCK'
                THEN 1 ELSE 0
            END
        )
        /
        COUNT(
            CASE
                WHEN created_on BETWEEN '2025-12-01' AND '2025-12-27'
                     AND osa_remark IN ('INSTOCK','OOS','DELISTED')
                THEN 1
            END
        ),
        4
    ) AS osa_lsmd

FROM rb_pdp
WHERE brand_id=1
GROUP BY pf_id
ORDER BY pf_id;






SELECT
    pf_id,

    /* ---------- SOS MTD (1 Jan – 14 Jan) ---------- */
    ROUND(
        SUM(
            CASE
                WHEN created_on BETWEEN '2026-01-01' AND '2026-01-27'
                     AND keyword_search_rank BETWEEN 1 AND 15
                     AND brand_crawl = "McVitie's"
                THEN 1 ELSE 0
            END
        )
        /
        COUNT(
            CASE
                WHEN created_on BETWEEN '2026-01-01' AND '2026-01-27'
                     AND keyword_search_rank BETWEEN 1 AND 15
                THEN 1
            END
        ),
        4
    ) AS sos_mtd,

    /* ---------- SOS LSMD (1 Dec – 14 Dec) ---------- */
    ROUND(
        SUM(
            CASE
                WHEN created_on BETWEEN '2025-12-01' AND '2025-12-27'
                     AND keyword_search_rank BETWEEN 1 AND 15
                     AND brand_crawl = "McVitie's"
                THEN 1 ELSE 0
            END
        )
        /
        COUNT(
            CASE
                WHEN created_on BETWEEN '2025-12-01' AND '2025-12-27'
                     AND keyword_search_rank BETWEEN 1 AND 15
                THEN 1
            END
        ),
        4
    ) AS sos_lsmd

FROM rb_kw
WHERE keyword IN ("Biscuit",
"Digestive Biscuit",
"Cookies",
"Bisc")
GROUP BY pf_id
ORDER BY pf_id;

SELECT * FROM reviews WHERE DATE(created_time)="2026-01-20"


SELECT * FROM rb_sku_platform WHERE STATUS=1

