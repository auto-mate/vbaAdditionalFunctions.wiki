# Snippets 

* [API in VB](#api-in-vb)
  * [Call Back API](#call-back-api)
  * [Sleep](#sleep)
* [CMD](#cmd)
* [Common Classes](#common-classes)
* [HTML](#html)
* [Javascript](#javascript)
  * [Run Existing Script](#run-existing-script) 
  * [ADO](#ado)
  * [ADO WildCard For Access NOT just JavaScript!](#ado-wildcard)
  * [ADO MS Access In IE Javascript](#ado-access-in-ie-javascript)
* [Other](#other)
  * [Compile](#command-line-compile-to-exe)
  * [Hex and Oct](#conversions)
  * [Run an external program and wait](#run-external-program-and-wait)
  * [Desktop Windows Re Tile](#desktop-windows-re-tile)
  * [Formats](#formats)
  * [Clear Access Nulls](#clear-access-nulls)
* [SAP](#sap-in-vb)
  * [Find Element](#find-element)
  * [General Functions](#general-functions)
  * [Grab session already opened](#grab-session-already-opened)
* 
  * [Required Reference](#required-reference)
  * [Create Automation Object](#create-automation-object)
  * [Get Root Element](#get-root-element)
  * [Get All Children In Array](#get-all-children-in-array)
  * [Get a Value Procedure (Text and Number) and Use](#get-a-value-procedure-(text-and-number)-and-use)
  * [Get an Invoke Procedure and Use](#get-an-invoke-procedure-and-use)
  * [Get an Expand/Collapse Procedure and Use](#get-an-expand/collapse-procedure-and-use)
  * [Customised FindAll (e.g UIA_LocalizedControlTypePropertyId = "menu item")](#customised-findall-(e.g-uia-localizedcontroltypepropertyid-=-"menu-item"))
* [SQL](#sql)
  * [VBA ADODB Connect SQLServer](#vba-sqlserver-connection)
* [VBA Raw Cheat Sheet](https://raw.githubusercontent.com/auto-mate/vbaAdditionalFunctions/cf3baaf28c856a38ede6beeede3ee5911347ed63/cheatSheet)

## API in VB

  ### Call Back API
     AddressOf procedurename ( causes the address of the procedure it precedes to be passed to an API procedure that expects a function pointer )
  ### Sleep
     Private Declare Sub Sleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)


## CMD
     ### Multipart Commands
     & (Runs multiple commands eg "DIR & PAUSE") 
     ### Prompt
     Prompt $P$G x:\\\\\> $P=Path $G =>
     ### Redirect
     1> newfile.txt = STDOUT to newfile.txt
     2> errfile.txt = STDERR to errfile.txt
    

  
## Common Classes

    Use CreateObject("") with ..

    Outlook.Application
    Excel.Application
    Word.Application
    Powerpoint.Application
    Access.Application
    Wscript.Shell  

    Dim X as New ...  

    InternetExplorer (Turn Off Enable Protected Mode if dissconnection!)

## HTML
  ### < x m p > for code!!


## IE Browser Via VBA
  ### Run Javascript in IE browser [Existing and Injected]

     Sub OpenBrowserAndRunInjectedJavaScript()  

      'NB Add Refs Internet Controls IEFrame.dll AND HTML Object Library mshtml.tlb  
      '----------------------------------------------------------------------------  

      'Run Injected Script
      '-------------------
      Dim ie As New InternetExplorer, doc As HTMLDocument: ie.Visible = True: ie.Navigate2 "www.bbc.co.uk"  
      Do While ie.readyState <> READYSTATE_COMPLETE: DoEvents: Loop: Set doc = ie.document  
      doc.parentWindow.execScript "alert('OK');", "Javascript"  

      'Run Known Function (Here In a Frame)
      '------------------------------------
      ie.Navigate2 "https://www.w3schools.com/js/tryit.asp?filename=tryjs_whereto_external" 
      Do While ie.readyState <> READYSTATE_COMPLETE: DoEvents: Loop
      Set doc = ie.document  
      doc.frames("iframeResult").execScript "myFunction();", "Javascript"
      ie.Quit
    End Sub  


## Javascript
### Run Existing Script
### Run Javascript that exists in a named frame  
    document.iframeResult.window.myFunction() 
[runs myFunction from browser console when its in an iframe called "iframeResult"]
### ADO
### ADO WildCard
    Not Just JavaScript but [  U S E  %    N O T  *   ] when using LIKE in Access even if query saved in Access!
### ADO Access in IE Javascript 
 ****   Get Recordset from MSAccess as Javascript Array For File "C:\\FolderA\\FolderB\\..\\...DatabaseName.accdb" And PASSWORD='password' [IE Only]
  
    function ReadAccess(sql) {var adoConn = new ActiveXObject("ADODB.Connection");

      var adoRS = new ActiveXObject("ADODB.Recordset");

      try {adoConn.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source='C:\\FolderA\\FolderB..\\..\\DatabaseName.accdb';Jet OLEDB:Database Password='password'");}  

      catch(err) {alert(err + "Login Error");} 

      adoRS.Open(sql, adoConn, 1, 3); 
      var fc = adoRS.Fields.Count; 
      ds=[]; 

      while (adoRS.EOF==false)    
        {rs=[]; 

         for (i=0;i<fc;i++) 
           {rc=adoRS.Fields(i).value.toString();
            rs.push(rc);
           } 

        ds.push(rs); 
        adoRS.moveNext();
        } 

      adoRS.Close(); 
      adoConn.Close(); 

      return ds;
      }  

## Other

  ### Command Line Compile to exe 

   [Go To vbc.exe path then run]
    
    vbc.exe /t:exe /debug+ /optionstrict+ /out:\\SomePathandOutFile.exe \\SomePathandInFile.vb

  ### Conversions

    Oct Conversion &O10 = 8
    Hex Conversion &H10 = 16

  ### Run external program and wait
   
    Dim obj As Object: Set obj = CreateObject("Wscript.Shell"): obj.Run "cmd /C dir & pause", , True

  ### Desktop Windows Re Tile  

    Dim x As New Shell32.Shell: x.CascadeWindows: x.TileHorizontally: x.TileVertically: x.ToggleDesktop:x.ShutdownWindows`   

  ### Formats

    format(now(),"\Quarter Q DDDD-DDD-DD-MMMM-MMM-MM-M-YYYY HH:MM:SS \Week WW")=Quarter 2 Monday-Mon-10-April-Apr-04-4-2017 09:46:23 Week 15

    format(1234567.20,"#,###,.00")=1234.57 

*NB Use Chr(34) Not " when using in code*

  ### Clear Access Nulls

    Function NullRem(TableName As String)  
      Dim rcs As Recordset  
      Set rcs = CurrentDb.OpenRecordset("SELECT TOP 1 * FROM [" & TableName & "]")  
  
      If Not rcs.EOF Then 'Do ALL    
      For n = 0 To rcs.Fields.Count - 1
       
        fldName = rcs.Fields(n).Name  
        Debug.Print "updating " & fldName: DoEvents
       
        Select Case rcs.Fields(n).Type
    
          '1 Bool  
           Case 1
    
         ' 4 Number Long Int  
           Case 4  
             SQL = "UPDATE [" & TableName & "] SET [" & fldName & "] = 0 WHERE [" & fldName & "] Is Null"
    
         ' 7 Number Double  
           Case 7  
             SQL = "UPDATE [" & TableName & "] SET [" & fldName & "] = 0 WHERE [" & fldName & "] Is Null"
    
          ' 8 Date/Time  
            Case 8  
              SQL = "UPDATE [" & TableName & "] SET [" & fldName & "] = #1/1/2000# WHERE [" & fldName & "] Is Null"  
          
          '10 Text  
           Case 10  
             SQL = "UPDATE [" & TableName & "] SET [" & fldName & "] = """" WHERE [" & fldName & "] Is Null"  
  
        End Select
    
        CurrentDb.Execute (SQL)  
        Debug.Print "RecordsAffected [" & TableName & "].[" & fldName & "] = " & CurrentDb.RecordsAffected: DoEvents  
     Next  
  
     End If 'End Do ALL  

    End Function  


## SAP in VB

  ### Find Element
     sessionN.findById("ID").SelectAfunction
  ### General Functions
    .Maximize
    .pressToolbarButton "&MB_VARIANT"
    .pressToolbarContextButton "&MB_EXPORT"
    .SelectContextMenuItem "&PC"
    .SetFocus
    .Select
    .SendVkey
  #### Button Functions
    .press
  #### Check Box Functions
    .Selected=True
  #### List Box Functions
    .Key="n"
  #### ShellGrid Functions
    .visiblerowcount 
    .getcellvalue(n, "COLUMN NAME") 
    .currentCellRow = n
    .selectedRows = "" & n & ""
    .doubleClickCurrentCell
    .ClickCurrentCell
  #### Text Box Functions
    .text

  ### Grab session already opened
    Set SapApplication = SapGuiAuto.GetScriptingEngine  
    Set Connection = SapApplication.OpenConnection("Your Systems Name", True)  
    Set sessionN = Connection.Children(0)

    
##  UI in VBA [nameOfYourChoice]

  ### Required Reference 
    C:\windows\system32\UIAutomationCore.dll

  ### Create Automation Object

    Dim [UIObj] as New CUIAutomation

  ### Get Root Element

    Dim [Dsktp] As IUIAutomationElement : Set [Dsktp] = [UIObj].GetRootElement 

  ### Get All Children In Array

    Dim [DtChildNodes] As IUIAutomationElementArray : Set [DtChildNodes] = [Dsktp].FindAll(TreeScope_Children, Auto.CreateTrueCondition)

  ### Get a Value Procedure (Text and Number) and Use
 
    Dim [VAL] As IUIAutomationValuePattern : Set [VAL] = [DialogNodes].GetElement([n]).GetCurrentPattern(UIA_PatternIds.UIA_ValuePatternId) :[VAL].SetValue [MyFilename]

  ### Get an Invoke Procedure and Use
    Dim [INV] As IUIAutomationInvokePattern : Set [INV] = [obSubMenuList].GetElement([n]).GetCurrentPattern(UIA_PatternIds.UIA_InvokePatternId) : [INV].Invoke

  ### Get an Expand/Collapse Procedure and Use

    Dim [EXP] As IUIAutomationExpandCollapsePattern : Set [EXP] = [obMenuList].GetElement([n]).GetCurrentPattern(UIA_PatternIds.UIA_ExpandCollapsePatternId):[EXP].Expand

  ### Customised FindAll (e.g UIA_LocalizedControlTypePropertyId = "menu item")
    Dim [SubMenuList] As IUIAutomationElementArray
    Set [SubMenuList] = [DtChildNodes].GetElement([n]).FindAll(TreeScope_Subtree, Auto.CreatePropertyCondition(UIA_PropertyIds.UIA_LocalizedControlTypePropertyId, "menu item"))    

 
## SQL

  ### VBA-SqlServer Connection

    Sub SQLServerConn()

    Dim conn As ADODB.Connection
    Dim rs As ADODB.Recordset
    Dim sConnString As String
 
    ' Create the connection string.
    sConnString = "Provider=SQLOLEDB;Data Source=< S E R V E R >\< S Q L E X P R E S S >;" & _
                  "Initial Catalog=< D B N A M E >;" & _
                  "Integrated Security=SSPI;"
    
    ' Create the Connection and Recordset objects.
    Set conn = New ADODB.Connection
    Set rs = New ADODB.Recordset
    
    ' Open the connection and execute.
    conn.Open sConnString
    Set rs = conn.Execute("SELECT * FROM < T A B L E >;")

    Do While Not rs.EOF
      Debug.Print rs(0)
      rs.MoveNext
    Loop
    
    Set rs = Nothing
    Set conn = Nothing
 
    End Sub


********