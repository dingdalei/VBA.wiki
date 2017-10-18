The example below creates a text file at the location “D:Temp” under the name “Test.txt” and writes all the data in column A to it:

```VBA
Sub Example2()
  Dim flag As Boolean 
  Dim i As Integer 
  
  'open the file for writing 
  Open "D:TempTest.txt" For Output As #4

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
End Sub 
```
[Source](https://gist.github.com/dingdalei/fe72f66a94bdc9a8fd9b4ce58785d502)

[Reference](http://software-solutions-online.com/vba-excel-writing-to-a-text-file/)
