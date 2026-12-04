/*
    Electricity Consumption - Power BI views (SIMPLE VERSION)
    SQL Server 2016 SP1 or newer (uses CREATE OR ALTER VIEW)

    What this script does
    ---------------------
    It creates the SAME 7 views that Power BI imports, with the SAME names,
    the SAME columns and the SAME keys, so the 7 relationships do not change:

        Acorn             <- pbi.vw_pbi_acorn
        Segment           <- pbi.vw_pbi_segment
        House             <- pbi.vw_pbi_house
        Day               <- pbi.vw_pbi_day
        Hour              <- pbi.vw_pbi_hour
        EnergyHouseDay    <- pbi.vw_pbi_energy_house_day
        EnergySegmentHour <- pbi.vw_pbi_energy_segment_hour

   ============================================================
   Step 0: schema
   ============================================================ */
IF SCHEMA_ID(N'pbi') IS NULL
    EXEC(N'CREATE SCHEMA pbi');
GO

/* ============================================================
   Step 1 (helper, NOT loaded into Power BI):
   give every house its segment_key.

   A segment = one distinct combination of (Acorn, Acorn_grouped, stdorToU).
   DENSE_RANK numbers each distinct combination 1,2,3,... in the order
   stdorToU, Acorn, Acorn_grouped. Houses with the same combination get the
   same number, and NULLs are treated as equal to each other.
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_house_segment AS
SELECT
    LCLid,
    Acorn,
    Acorn_grouped,
    stdorToU,
    CAST(DENSE_RANK() OVER (ORDER BY stdorToU, Acorn, Acorn_grouped) AS INT) AS segment_key
FROM dbo.dim_house;
GO

/* ============================================================
   View 1: Acorn  (one row per ACORN code, just renamed columns)
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_pbi_acorn AS
SELECT
    acorn_code,
    population__age__aged_75_plus                              AS age_75_plus_value,
    housing__house_type__detached_house                        AS detached_house_value,
    housing__house_type__flat_or_maisonette                    AS flat_maisonette_value,
    housing__house_size__number_of_beds_4                      AS beds_4_value,
    housing__house_tenure__owner_occupied                      AS owner_occupied_value,
    family__household_size__household_size_1_person            AS household_1_person_value,
    family__household_size__household_size_5plus_persons       AS household_5plus_value,
    economy__economic_activity__retired                        AS retired_value,
    transport__travel_to_work__work_mainly_at_or_from_home     AS work_from_home_value,
    finance__household_annual_income__average_household_income AS avg_household_income_value
FROM dbo.dim_acorn;
GO

/* ============================================================
   View 2: Segment  (one row per distinct Acorn + group + tariff)
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_pbi_segment AS
SELECT
    s.segment_key,
    s.Acorn         AS acorn_code,
    s.Acorn_grouped AS acorn_group,
    s.stdorToU      AS tariff_code,
    CASE s.stdorToU
        WHEN 'Std' THEN 'Standard'
        WHEN 'ToU' THEN 'Time of Use (Dynamic)'
        ELSE 'Unknown'
    END AS tariff_group,
    CASE
        WHEN s.Acorn IS NOT NULL            THEN 'Classified'
        WHEN s.Acorn_grouped = 'ACORN-U'    THEN 'Acorn missing - grouped as ACORN-U'
        ELSE                                     'Acorn missing - group missing'
    END AS acorn_status,
    COALESCE
    (
        s.Acorn,
        CASE
            WHEN s.Acorn_grouped = 'ACORN-U' THEN 'Unclassified (ACORN-U group)'
            ELSE 'Unclassified (missing)'
        END
    ) AS acorn_display,
    CASE s.stdorToU
        WHEN 'Std' THEN 'Standard'
        WHEN 'ToU' THEN 'ToU'
        ELSE 'Unknown'
    END
    + ' | ' + COALESCE(s.Acorn, 'Unclassified') AS segment_label
FROM
(
    SELECT DISTINCT segment_key, Acorn, Acorn_grouped, stdorToU
    FROM pbi.vw_house_segment
) AS s;
GO

/* ============================================================
   View 3: House  (one row per household, with coverage info)
   Step a: per-house summary of the readings (cov)
   Step b: attach it to every house, including houses with no readings (h)
   Step c: add the two columns that depend on the others
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_pbi_house AS
WITH cov AS
(
    SELECT
        LCLid,
        MIN(tstp)                       AS first_reading_tstp,
        MAX(tstp)                       AS last_reading_tstp,
        COUNT(*)                        AS reading_count,
        COUNT(*) - COUNT(energy_kwh)    AS null_energy_reading_count
    FROM dbo.fact_energy_usage
    GROUP BY LCLid
),
h AS
(
    SELECT
        hs.LCLid,
        hs.segment_key,
        CAST(CASE WHEN c.LCLid IS NULL THEN 0 ELSE 1 END AS BIT)   AS has_consumption,
        c.first_reading_tstp,
        c.last_reading_tstp,
        ISNULL(c.reading_count, 0)                                 AS reading_count,
        ISNULL(c.null_energy_reading_count, 0)                     AS null_energy_reading_count,
        -- NULL automatically for houses with no readings
        DATEDIFF(HOUR, c.first_reading_tstp, c.last_reading_tstp) + 1 AS expected_hours_in_observed_span
    FROM pbi.vw_house_segment AS hs
    LEFT JOIN cov AS c
        ON c.LCLid = hs.LCLid
)
SELECT
    LCLid,
    segment_key,
    has_consumption,
    first_reading_tstp,
    last_reading_tstp,
    reading_count,
    null_energy_reading_count,
    expected_hours_in_observed_span,
    expected_hours_in_observed_span - reading_count AS internal_missing_hours,
    CASE
        WHEN has_consumption = 0                                  THEN 'No consumption records'
        WHEN expected_hours_in_observed_span - reading_count = 0  THEN 'Complete within observed span'
        ELSE                                                           'Has internal missing hours'
    END AS coverage_status
FROM h;
GO

/* ============================================================
   View 4: Day  (one row per calendar day + daily weather)
   The days come from dim_time itself (8,760 hours = 365 days),
   so no number generator and no extra join are needed.
   weekday_number is 1 = Monday. 1900-01-01 was a Monday, so the result
   does not depend on SQL Server language / DATEFIRST settings.
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_pbi_day AS
WITH daily AS
(
    SELECT
        CAST([datetime] AS DATE)                                  AS calendar_date,
        DATEDIFF(DAY, '19000101', CAST([datetime] AS DATE)) % 7 + 1 AS weekday_number,
        AVG(temperature)      AS mean_hourly_temperature,
        MIN(temperature)      AS min_hourly_temperature,
        MAX(temperature)      AS max_hourly_temperature,
        AVG(feels_like_temp)  AS mean_hourly_feels_like,
        AVG(dew_point)        AS mean_hourly_dew_point,
        AVG(humidity)         AS mean_hourly_humidity,
        AVG(wind_speed)       AS mean_hourly_wind_speed,
        AVG(pressure)         AS mean_hourly_pressure,
        AVG(visibility)       AS mean_hourly_visibility,
        COUNT(*)              AS weather_hour_count,
        COUNT(temperature)    AS temperature_valid_hour_count
    FROM dbo.dim_time
    GROUP BY
        CAST([datetime] AS DATE),
        DATEDIFF(DAY, '19000101', CAST([datetime] AS DATE)) % 7 + 1
)
SELECT
    CONVERT(INT, CONVERT(CHAR(8), calendar_date, 112)) AS date_key,
    calendar_date,
    YEAR(calendar_date)                                AS [year],
    MONTH(calendar_date)                               AS month_number,
    CHOOSE
    (
        MONTH(calendar_date),
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ) AS month_name,
    CONVERT(CHAR(7), calendar_date, 120)               AS year_month,
    DAY(calendar_date)                                 AS day_of_month,
    weekday_number,
    CHOOSE
    (
        weekday_number,
        'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'
    ) AS day_name,
    CASE WHEN weekday_number >= 6 THEN 1 ELSE 0 END    AS is_weekend,
    CASE WHEN weekday_number >= 6 THEN 'Weekend' ELSE 'Weekday' END AS day_type,
    CASE
        WHEN MONTH(calendar_date) IN (12, 1, 2) THEN 'Winter'
        WHEN MONTH(calendar_date) IN (3, 4, 5)  THEN 'Spring'
        WHEN MONTH(calendar_date) IN (6, 7, 8)  THEN 'Summer'
        ELSE 'Autumn'
    END AS season_meteorological,
    mean_hourly_temperature,
    min_hourly_temperature,
    max_hourly_temperature,
    mean_hourly_feels_like,
    mean_hourly_dew_point,
    mean_hourly_humidity,
    mean_hourly_wind_speed,
    mean_hourly_pressure,
    mean_hourly_visibility,
    weather_hour_count,
    temperature_valid_hour_count
FROM daily;
GO

/* ============================================================
   View 5: Hour  (one row per hour + hourly weather)
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_pbi_hour AS
SELECT
    hour_key,
    [datetime]                                                          AS hour_timestamp,
    CONVERT(INT, CONVERT(CHAR(8), CAST([datetime] AS DATE), 112))       AS date_key,
    DATEPART(HOUR, [datetime])                                          AS hour_of_day,
    tariff_type                                                         AS tariff_type_hourly,
    temperature,
    feels_like_temp,
    dew_point,
    humidity,
    pressure,
    visibility,
    wind_speed,
    weather_condition
FROM dbo.dim_time;
GO

/* ============================================================
   View 6: EnergyHouseDay  (fact: one house in one day)
   Straight GROUP BY on the 46M-row fact table.
   valid_reading_count   = readings that are not NULL
   missing_reading_count = readings that are NULL
   CAST to FLOAT keeps Power BI from turning the kWh into a 4-decimal type.
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_pbi_energy_house_day AS
SELECT
    f.LCLid,
    CONVERT(INT, CONVERT(CHAR(8), CAST(f.tstp AS DATE), 112))  AS date_key,
    CAST(SUM(f.energy_kwh) AS FLOAT)                           AS total_energy_kwh,
    COUNT(*)                                                   AS reading_count,
    COUNT(f.energy_kwh)                                        AS valid_reading_count,
    COUNT(*) - COUNT(f.energy_kwh)                             AS missing_reading_count,
    SUM(CASE WHEN f.energy_kwh = 0 THEN 1 ELSE 0 END)          AS zero_reading_count
FROM dbo.fact_energy_usage AS f
GROUP BY
    f.LCLid,
    CAST(f.tstp AS DATE);
GO

/* ============================================================
   View 7: EnergySegmentHour  (fact: one segment in one hour)
   Step a: add the house's segment and sum per (segment, hour)
   Step b: add the effective tariff for that hour:
           ToU segments -> the hour's tariff (High / Normal / Low)
           Std segments -> 'Standard'
   ============================================================ */
CREATE OR ALTER VIEW pbi.vw_pbi_energy_segment_hour AS
WITH agg AS
(
    SELECT
        hs.segment_key,
        hs.stdorToU,
        f.hour_key,
        CAST(SUM(f.energy_kwh) AS FLOAT)   AS total_energy_kwh,
        COUNT(*)                           AS reading_count,
        COUNT(f.energy_kwh)                AS valid_reading_count,
        COUNT(*) - COUNT(f.energy_kwh)     AS missing_reading_count
    FROM dbo.fact_energy_usage AS f
    JOIN pbi.vw_house_segment AS hs
        ON hs.LCLid = f.LCLid
    GROUP BY
        hs.segment_key,
        hs.stdorToU,
        f.hour_key
)
SELECT
    a.segment_key,
    a.hour_key,
    a.total_energy_kwh,
    a.reading_count,
    a.valid_reading_count,
    a.missing_reading_count,
    a.valid_reading_count AS active_house_count,   -- one row per house per hour, so valid readings = active houses
    CASE a.stdorToU
        WHEN 'ToU' THEN t.tariff_type
        WHEN 'Std' THEN 'Standard'
        ELSE 'Unknown'
    END AS effective_tariff_type
FROM agg AS a
JOIN dbo.dim_time AS t
    ON t.hour_key = a.hour_key;
GO


/* ############################################################
   PART 2: VALIDATION (read-only SELECTs)
   Same checks as the old script, but reading from the new views.
   ############################################################ */

SELECT
    (SELECT SUM(CAST(reading_count AS BIGINT))         FROM pbi.vw_pbi_energy_house_day)     AS hd_readings,
    (SELECT SUM(CAST(reading_count AS BIGINT))         FROM pbi.vw_pbi_energy_segment_hour)  AS sh_readings,
    (SELECT SUM(CAST(missing_reading_count AS BIGINT)) FROM pbi.vw_pbi_energy_house_day)     AS hd_nulls,
    (SELECT SUM(CAST(missing_reading_count AS BIGINT)) FROM pbi.vw_pbi_energy_segment_hour)  AS sh_nulls,
    (SELECT SUM(total_energy_kwh)                      FROM pbi.vw_pbi_energy_house_day)     AS hd_kwh,
    (SELECT SUM(total_energy_kwh)                      FROM pbi.vw_pbi_energy_segment_hour)  AS sh_kwh,
    (SELECT COUNT(*)                                   FROM pbi.vw_pbi_house)                AS houses,
    (SELECT COUNT(*) FROM pbi.vw_pbi_house WHERE has_consumption = 1)                        AS houses_with_data,
    (SELECT COUNT(*) FROM pbi.vw_pbi_house WHERE has_consumption = 0)                        AS houses_no_data;
GO

-- V2: calendar coverage and orphan keys (a fact key with no matching dimension row).
SELECT
    (SELECT COUNT(*)      FROM pbi.vw_pbi_day) AS days,
    (SELECT MIN(date_key) FROM pbi.vw_pbi_day) AS min_dk,
    (SELECT MAX(date_key) FROM pbi.vw_pbi_day) AS max_dk,
    (SELECT COUNT(*) FROM pbi.vw_pbi_energy_house_day AS f
      WHERE NOT EXISTS (SELECT 1 FROM pbi.vw_pbi_day     AS d WHERE d.date_key    = f.date_key))    AS orphan_day,
    (SELECT COUNT(*) FROM pbi.vw_pbi_energy_house_day AS f
      WHERE NOT EXISTS (SELECT 1 FROM pbi.vw_pbi_house   AS h WHERE h.LCLid       = f.LCLid))       AS orphan_house,
    (SELECT COUNT(*) FROM pbi.vw_pbi_energy_segment_hour AS f
      WHERE NOT EXISTS (SELECT 1 FROM pbi.vw_pbi_hour    AS t WHERE t.hour_key    = f.hour_key))    AS orphan_hour,
    (SELECT COUNT(*) FROM pbi.vw_pbi_energy_segment_hour AS f
      WHERE NOT EXISTS (SELECT 1 FROM pbi.vw_pbi_segment AS s WHERE s.segment_key = f.segment_key)) AS orphan_segment,
    (SELECT COUNT(*) FROM pbi.vw_pbi_hour AS hr
      WHERE NOT EXISTS (SELECT 1 FROM pbi.vw_pbi_day     AS d WHERE d.date_key    = hr.date_key))   AS orphan_hour_to_day,
    (SELECT COUNT(*) FROM pbi.vw_pbi_house AS hs
      WHERE NOT EXISTS (SELECT 1 FROM pbi.vw_pbi_segment AS s WHERE s.segment_key = hs.segment_key)) AS orphan_house_to_segment,
    (SELECT COUNT(*) FROM pbi.vw_pbi_day WHERE ISNULL(weather_hour_count, 0) <> 24)                  AS days_not_24h;
GO

-- V3: households without any consumption records. Expected: 38 rows.
SELECT LCLid, segment_key
FROM pbi.vw_pbi_house
WHERE has_consumption = 0
ORDER BY LCLid;
GO

-- V4: household coverage summary.
SELECT
    COUNT(*) AS houses_with_readings,
    SUM(CASE WHEN internal_missing_hours > 0 THEN 1 ELSE 0 END) AS houses_with_internal_gaps,
    SUM(internal_missing_hours)                                 AS total_internal_missing_hours,
    SUM(null_energy_reading_count)                              AS total_null_readings,
    SUM(CASE WHEN first_reading_tstp > '2025-01-01T00:00:00' THEN 1 ELSE 0 END) AS starts_after_year_start,
    SUM(CASE WHEN last_reading_tstp  < '2025-12-31T23:00:00' THEN 1 ELSE 0 END) AS ends_before_year_end
FROM pbi.vw_pbi_house
WHERE has_consumption = 1;
GO

-- V5: the five highest readings, for inspection only (nothing is deleted).
SELECT TOP (5) LCLid, tstp, energy_kwh
FROM dbo.fact_energy_usage
ORDER BY energy_kwh DESC;
GO


/* ############################################################
   PART 3 (OPTIONAL): PROVE the new views equal the old tables.
   Only works if the OLD script was run before, because it compares against
   the old physical tables pbi.dim_segment, pbi.dim_house,
   pbi.energy_house_day and pbi.energy_segment_hour.
   Every "old_not_in_new" and "new_not_in_old" must be 0.
   The kWh difference should be 0 or a tiny float rounding value (about 1e-6).
   ############################################################ */

-- C1: Segment
SELECT
    (SELECT COUNT(*) FROM (
        SELECT segment_key, Acorn, Acorn_grouped, stdorToU FROM pbi.dim_segment
        EXCEPT
        SELECT segment_key, acorn_code, acorn_group, tariff_code FROM pbi.vw_pbi_segment) AS x) AS old_not_in_new,
    (SELECT COUNT(*) FROM (
        SELECT segment_key, acorn_code, acorn_group, tariff_code FROM pbi.vw_pbi_segment
        EXCEPT
        SELECT segment_key, Acorn, Acorn_grouped, stdorToU FROM pbi.dim_segment) AS x) AS new_not_in_old;
GO

-- C2: House
SELECT
    (SELECT COUNT(*) FROM (
        SELECT LCLid, segment_key, has_consumption, first_reading_tstp, last_reading_tstp, reading_count,
               null_energy_reading_count, expected_hours_in_observed_span, internal_missing_hours
        FROM pbi.dim_house
        EXCEPT
        SELECT LCLid, segment_key, has_consumption, first_reading_tstp, last_reading_tstp, reading_count,
               null_energy_reading_count, expected_hours_in_observed_span, internal_missing_hours
        FROM pbi.vw_pbi_house) AS x) AS old_not_in_new,
    (SELECT COUNT(*) FROM (
        SELECT LCLid, segment_key, has_consumption, first_reading_tstp, last_reading_tstp, reading_count,
               null_energy_reading_count, expected_hours_in_observed_span, internal_missing_hours
        FROM pbi.vw_pbi_house
        EXCEPT
        SELECT LCLid, segment_key, has_consumption, first_reading_tstp, last_reading_tstp, reading_count,
               null_energy_reading_count, expected_hours_in_observed_span, internal_missing_hours
        FROM pbi.dim_house) AS x) AS new_not_in_old;
GO

-- C3: EnergyHouseDay (kWh compared as a total because it is FLOAT)
SELECT
    (SELECT COUNT(*) FROM (
        SELECT LCLid, date_key, reading_count, valid_reading_count, missing_reading_count, zero_reading_count
        FROM pbi.energy_house_day
        EXCEPT
        SELECT LCLid, date_key, reading_count, valid_reading_count, missing_reading_count, zero_reading_count
        FROM pbi.vw_pbi_energy_house_day) AS x) AS old_not_in_new,
    (SELECT COUNT(*) FROM (
        SELECT LCLid, date_key, reading_count, valid_reading_count, missing_reading_count, zero_reading_count
        FROM pbi.vw_pbi_energy_house_day
        EXCEPT
        SELECT LCLid, date_key, reading_count, valid_reading_count, missing_reading_count, zero_reading_count
        FROM pbi.energy_house_day) AS x) AS new_not_in_old,
    (SELECT SUM(total_energy_kwh) FROM pbi.energy_house_day)
  - (SELECT SUM(total_energy_kwh) FROM pbi.vw_pbi_energy_house_day) AS kwh_difference;
GO

-- C4: EnergySegmentHour
SELECT
    (SELECT COUNT(*) FROM (
        SELECT segment_key, hour_key, reading_count, valid_reading_count, missing_reading_count
        FROM pbi.energy_segment_hour
        EXCEPT
        SELECT segment_key, hour_key, reading_count, valid_reading_count, missing_reading_count
        FROM pbi.vw_pbi_energy_segment_hour) AS x) AS old_not_in_new,
    (SELECT COUNT(*) FROM (
        SELECT segment_key, hour_key, reading_count, valid_reading_count, missing_reading_count
        FROM pbi.vw_pbi_energy_segment_hour
        EXCEPT
        SELECT segment_key, hour_key, reading_count, valid_reading_count, missing_reading_count
        FROM pbi.energy_segment_hour) AS x) AS new_not_in_old,
    (SELECT SUM(total_energy_kwh) FROM pbi.energy_segment_hour)
  - (SELECT SUM(total_energy_kwh) FROM pbi.vw_pbi_energy_segment_hour) AS kwh_difference;
GO


