' --- VERSÃO DE DEBUG ---
' Removido "On Error Resume Next" global para mostrar o erro real

Dim oWMI, strKeyPath, strValueName, FoundKey
FoundKey = False

' Tenta obter o objeto WMI para o Registro
On Error Resume Next
Set oWMI = GetObject("winmgmts:\\.\root\default:StdRegProv")
If Err.Number <> 0 Then
    WScript.Echo "ERRO FATAL: Não foi possível se conectar ao provedor de registro WMI." & vbCrLf & _
                 "Por favor, EXECUTE COMO ADMINISTRADOR." & vbCrLf & vbCrLf & _
                 "Erro: " & Err.Description
    WScript.Quit
End If
On Error GoTo 0 ' Desliga o 'Resume Next'

strValueName = "DigitalProductID"

' Tenta caminhos de 64-bit e 32-bit (WOW6432Node)
TryRegistryPath "SOFTWARE\Microsoft\Office", "16.0"
If Not FoundKey Then TryRegistryPath "SOFTWARE\Wow6432Node\Microsoft\Office", "16.0"
If Not FoundKey Then TryRegistryPath "SOFTWARE\Microsoft\Office", "15.0"
If Not FoundKey Then TryRegistryPath "SOFTWARE\Wow6432Node\Microsoft\Office", "15.0"
If Not FoundKey Then TryRegistryPath "SOFTWARE\Microsoft\Office", "14.0"
If Not FoundKey Then TryRegistryPath "SOFTWARE\Wow6432Node\Microsoft\Office", "14.0"
If Not FoundKey Then TryRegistryPath "SOFTWARE\Microsoft\Office", "12.0"
If Not FoundKey Then TryRegistryPath "SOFTWARE\Wow6432Node\Microsoft\Office", "12.0"


If Not FoundKey Then
    WScript.Echo "Concluído. Nenhuma chave de produto do Office foi encontrada."
End If

' Função que tenta ler as subchaves de registro
Sub TryRegistryPath(basePath, version)
    Const HKEY_LOCAL_MACHINE = &H80000002
    Dim arrSubKeys, strSubKey, strProductKey, strFullSubKeyPath, arrValue, retVal
    
    strKeyPath = basePath & "\" & version & "\Registration"
    
    ' Tenta enumerar as subchaves (GUIDs)
    retVal = oWMI.EnumKey(HKEY_LOCAL_MACHINE, strKeyPath, arrSubKeys)
    
    ' Se retVal <> 0, a chave não existe ou não há permissão.
    If retVal <> 0 Then
        ' WScript.Echo "Aviso: Caminho não encontrado ou sem acesso: " & strKeyPath
        Exit Sub 
    End If

    If IsArray(arrSubKeys) Then
        For Each strSubKey In arrSubKeys
            strFullSubKeyPath = strKeyPath & "\" & strSubKey
            
            ' Tenta ler o valor binário 'DigitalProductID'
            retVal = oWMI.GetBinaryValue(HKEY_LOCAL_MACHINE, strFullSubKeyPath, "DigitalProductID", arrValue)
            
            If retVal = 0 And IsArray(arrValue) Then
                strProductKey = DecodeProductKey(arrValue)
                If strProductKey <> "" Then
                    WScript.Echo "Chave do Office Encontrada: " & strProductKey
                    FoundKey = True
                    Exit For
                End If
            Else
                ' Se falhar, tenta 'DigitalProductID' (com ID maiúsculo)
                retVal = oWMI.GetBinaryValue(HKEY_LOCAL_MACHINE, strFullSubKeyPath, "DigitalProductID", arrValue)
                If retVal = 0 And IsArray(arrValue) Then
                    strProductKey = DecodeProductKey(arrValue)
                    If strProductKey <> "" Then
                        WScript.Echo "Chave do Office Encontrada: " & strProductKey
                        FoundKey = True
                        Exit For
                    End If
                End If
            End If
        Next
    End If
End Sub

' Função para decodificar o array de bytes
Function DecodeProductKey(DigitalProductID)
    On Error Resume Next ' Proteção específica para a matemática de decodificação
    Const KeyOffset = 52
    Dim arrChars
    arrChars = Array("B", "C", "D", "F", "G", "H", "J", "K", "M", "P", "Q", "R", "T", "V", "W", "X", "Y", "2", "3", "4", "6", "7", "8", "9")
    
    Dim i, j, intCurrent, strKey
    
    For i = 24 To 0 Step -1
        intCurrent = 0
        For j = 14 To 0 Step -1
            intCurrent = (intCurrent * 256) Xor DigitalProductID(j + KeyOffset)
            DigitalProductID(j + KeyOffset) = (intCurrent \ 24)
            intCurrent = intCurrent Mod 24
        Next
        strKey = arrChars(intCurrent) & strKey
        If (i Mod 5 = 0) And (i <> 0) Then
            strKey = "-" & strKey
        End If
    Next
    
    If Err.Number <> 0 Then
        DecodeProductKey = "" ' Retorna vazio se a decodificação falhar
    Else
        DecodeProductKey = strKey
    End If
    On Error GoTo 0
End Function