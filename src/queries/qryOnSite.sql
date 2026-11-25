SELECT d.LogID, Nz(d.LastName,a.LastName) AS LastName, Nz(d.FirstName,a.FirstName) AS FirstName, Nz(d.Company,a.Company) AS Company, d.TimeIn
FROM tblDailyLog AS d LEFT JOIN tblAgreementLog AS a ON d.AgreementID = a.AgreementID
WHERE d.TimeOut IS NULL
ORDER BY Nz(d.LastName,a.LastName), Nz(d.FirstName,a.FirstName);
