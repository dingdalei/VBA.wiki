* FileExist
1. Function ifFileExist ([Code](https://gist.github.com/dingdalei/11f92ad6b374c253332495dc8ebdf260) )
```VBA  
Function ifFileExist(FileFullName As String) As Boolean
  Dim myFile As Object
       
  Set myFile = CreateObject("Scripting.FileSystemObject")
       
  If myFile.fileexists(FileFullName) Then
    ifFileExist = True
 Else
    ifFileExist = Fals
 End If
End Function
```  

2. Function FileExists ([Code](https://gist.github.com/dingdalei/b7f3b2153ff54fa3552838919f1ea80b))
```VBA  
Public Function FileExists(File$) As Boolean
  FileExists = (Not LenB(Dir(File$)) = 0)
End Function
 ```  
