SELECT d.LogID, Nz(d.LastName,a.LastName) AS [Last Name], Nz(d.FirstName,a.FirstName) AS [First Name], Nz(d.Company,a.Company) AS Company, d.VisitDate AS [Date In], d.TimeIn AS [Time In], d.TimeOut AS [Time Out], d.TimeOutUnknown AS [Unknown]
FROM tblDailyLog AS d LEFT JOIN tblAgreementLog AS a ON d.AgreementID = a.AgreementID
WHERE d.TimeOut IS NULL
ORDER BY Nz(d.LastName,a.LastName), Nz(d.FirstName,a.FirstName);
