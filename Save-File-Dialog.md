In the example below the user will initially be asked to choose the location for the output text file using a save file dialog. A text file will then be created and the data in column A will be printed to the text file. For more information about save file dialogs please see the following links:

* [VBA Save File Dialog, FileDialog(msoFileDialogSaveAs)](http://software-solutions-online.com/vba-save-file-dialog-filedialogmsofiledialogsaveas/)
* [Excel VBA, Save File Dialog, GetSaveAsFilename](http://software-solutions-online.com/excel-vba-save-file-dialog-getsaveasfilename/)

```VBA
Sub Example3()
   Dim flag As Boolean 
   Dim i As Integer 
   Dim strPath As String 

   strPath = Application.GetSaveAsFilename(FileFilter:= _
    "Text Files (*.txt), *.txt", Title:="Save Location")
   
   If strPath <> "False" Then 
      'open the file for writing 
      Open strPath For Output As #4

      flag = True 
      i = 1 

      'keeps going until the end of the file is reacheed 
      While flag = True 
        'check if the current cell has data in it 
        If Cells(i, 1) <> "" Then 
          'write the data to the file 
          Write #4, Cells(i, 1)
          'go to next cell 
          i = i + 1 
        Else 
          'if the last row has been reached exit the loop 
          flag = False 
        End If 
      Wend 

      'close the file 
      Close #4 
   End If 
End Sub
```
