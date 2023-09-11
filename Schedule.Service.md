

```VBA
Set TS = CreateObject("Schedule.Service")
TS.Connect()

Set rootFolder = TS.GetFolder("\")
Set tasks = rootFolder.GetTasks(0)

If tasks.Count = 0 Then 
   Response.Write "No tasks are registered."
Else
   Response.Write "<b>Number of tasks registered: </b>" & tasks.Count & "<br>"

    For Each Task In Tasks
    	A = Task.Name
    	A = A & " " & Task.NextRunTime
    	A = A & " " & Task.LastTaskResult
    	Response.Write A & "<br>"
    Next
End If 
```