SELECT CrewKey, Count(*) AS CrewSize
FROM qryMusterCrew
GROUP BY CrewKey;
