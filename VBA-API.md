# Windows APIs in VB

## Call Back Procedures
AddressOf procedurename ( causes the address of the procedure it precedes to be passed to an API procedure that expects a function pointer )
## Sleep
Private Declare Sub Sleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)