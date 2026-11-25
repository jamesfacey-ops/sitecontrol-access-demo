SELECT LogID, VisitDate, TimeIn, TimeOut, SignOutDate
FROM tblDailyLog
WHERE (TimeIn Is Not Null AND TimeIn<#1/1/2000#) OR (TimeOut Is Not Null AND TimeOut<#1/1/2000#) OR (VisitDate Is Not Null AND VisitDate<#1/1/2000#) OR (SignOutDate Is Not Null AND SignOutDate<#1/1/2000#);
