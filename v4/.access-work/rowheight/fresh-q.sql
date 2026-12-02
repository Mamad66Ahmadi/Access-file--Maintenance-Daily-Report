SELECT R.ReportID, R.ReportDate, JalaliDate(R.ReportDate) AS JalaliDate, R.LocationTag, R.DepartmentID, D.DepartmentName, R.Description, Left(Nz(R.Description,''),255) AS DescriptionSort, P.ProjectName, R.ActualStart, R.PriorityID, T.PriorityName, R.Progress, R.ActionList, R.WorkOrderNumber, R.PermitNumber
FROM ((DailyReports AS R INNER JOIN Departments AS D ON R.DepartmentID = D.DepartmentID) LEFT JOIN Projects AS P ON R.ProjectID = P.ProjectID) LEFT JOIN Priority AS T ON R.PriorityID = T.PriorityID;

