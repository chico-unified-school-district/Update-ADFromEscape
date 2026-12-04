SELECT
    EmpId
  -- If NameFirstPreferred is present then use this as first name
  ,CASE
     WHEN NameFirstPreferred <> ''
      THEN NameFirstPreferred
     ELSE NameFirst
     END AS NameFirst
    , NameLast
    , NameMiddle
    , EmailWork
    , JobClassDescr
    , JobCategoryDescr
    , SiteId
    , SiteDescr
    , EmploymentStatusDescr
    , EmploymentStatusCode
    , EmploymentTypeCode
    ,EmploymentTypeDescr
    , PersonTypeDescr
		, (CASE
		WHEN NameFirstPreferred <> ''
		   THEN NameFirstPreferred
		ELSE NameFirst
		END
	 + ' ' + NameLast)       AS FullName
    , BargUnitID
    , PersonTypeId
FROM vwHREmploymentList
WHERE
 -- EmploymentStatusCode IN ('A','S')
   EmploymentStatusIsActive = 1
   AND BargUnitId = ''
   -- AND DateTimeEdited >= DATEADD(day,-60, GETDATE())
   -- AND empid in (1459,19003,18109,10274,18985,19018,19008,10274)
   -- AND EmpID IN (000000) -- For testing
ORDER BY EmpId;