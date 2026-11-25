SELECT IsShared, MusterSheet, Count(*) AS People
FROM qryMuster
GROUP BY IsShared, MusterSheet
ORDER BY IsShared, MusterSheet;
