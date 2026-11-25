SELECT c.LastName, c.FirstName, c.Company, c.TimeIn, c.MissingOrientation, c.OrientDate, c.MusterCompany, c.MusterWorkgroup, c.CrewKey, Nz(n.CrewSize, 0)+0 AS CrewSize
FROM qryMusterCrew AS c LEFT JOIN qryMusterCrewCounts AS n ON c.CrewKey = n.CrewKey;
