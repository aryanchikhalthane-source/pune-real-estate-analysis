-- Pune Real Estate Analysis: SQL queries (SQLite / PostgreSQL / MySQL compatible)
-- Load data/cleaned/pune_housing_cleaned.csv into a table named listings.

-- 1. Headline KPIs
SELECT COUNT(*) AS total_listings, ROUND(AVG(Price_Lakh),1) AS avg_price_lakh, ROUND(AVG(Price_per_sqft)) AS avg_ppsf
FROM listings;

-- 2. Most expensive vs best-value localities (min 50 listings)
SELECT Locality, COUNT(*) AS listings, ROUND(AVG(Price_Lakh),1) AS avg_price_lakh, ROUND(AVG(Price_per_sqft)) AS avg_ppsf
FROM listings GROUP BY Locality HAVING COUNT(*) >= 50 ORDER BY avg_ppsf DESC;

-- 3. Price per sqft by size group
SELECT Area_Group, COUNT(*) AS listings, ROUND(AVG(Price_per_sqft)) AS avg_ppsf
FROM listings GROUP BY Area_Group ORDER BY MIN(Area_sqft);

-- 4. Is a 3 BHK worth more than a 2 BHK in every locality?
SELECT Locality,
       ROUND(AVG(CASE WHEN BHK = 2 THEN Price_Lakh END),1) AS avg_2bhk,
       ROUND(AVG(CASE WHEN BHK = 3 THEN Price_Lakh END),1) AS avg_3bhk,
       ROUND(AVG(CASE WHEN BHK = 3 THEN Price_Lakh END) / AVG(CASE WHEN BHK = 2 THEN Price_Lakh END) - 1, 2) AS premium_3bhk
FROM listings GROUP BY Locality ORDER BY premium_3bhk DESC;

-- 5. Ready-to-move vs under-construction
SELECT Possession, COUNT(*) AS listings, ROUND(AVG(Price_per_sqft)) AS avg_ppsf
FROM listings WHERE Possession <> 'Not Specified' GROUP BY Possession;

-- 6. Budget band distribution
SELECT Budget_Band, COUNT(*) AS listings, ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM listings), 1) AS pct
FROM listings GROUP BY Budget_Band ORDER BY MIN(Price_Lakh);

-- 7. Localities priced above the city average per sqft (window function)
SELECT Locality, ROUND(AVG(Price_per_sqft)) AS avg_ppsf,
       ROUND(AVG(Price_per_sqft) - (SELECT AVG(Price_per_sqft) FROM listings)) AS vs_city_avg
FROM listings GROUP BY Locality HAVING AVG(Price_per_sqft) > (SELECT AVG(Price_per_sqft) FROM listings)
ORDER BY vs_city_avg DESC;
