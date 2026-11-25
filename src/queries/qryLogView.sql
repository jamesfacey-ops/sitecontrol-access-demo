SELECT d.VisitDate AS [Date In], Nz(d.LastName,a.LastName) AS [Last Name], Nz(d.FirstName,a.FirstName) AS [First Name], Nz(d.Company,a.Company) AS Company, d.TimeInMil AS [Time In], d.TimeOutMil AS [Time Out], d.TruckNumber AS Truck, d.Purpose, d.Notes, d.LogID
FROM tblDailyLog AS d LEFT JOIN tblAgreementLog AS a ON d.AgreementID = a.AgreementID
ORDER BY d.VisitDate DESC , d.TimeIn DESC;
