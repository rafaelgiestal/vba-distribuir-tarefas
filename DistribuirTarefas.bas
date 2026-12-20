Attribute VB_Name = "DistribuirTarefas"
Option Explicit

' Distribui tarefas entre as pessoas da equipe de forma equilibrada,
' respeitando quem sabe fazer cada tipo de tarefa e a prioridade de cada um.
'
' Aba "Equipe": coluna A com os nomes, linha 1 com os tipos de tarefa.
'   No cruzamento coloque 1, 2 ou 3 (1 = primeira opção para esse tipo)
'   ou X (sabe fazer, conta como 3). Vazio = não faz esse tipo.
' Aba "Tarefas": coluna A = tarefa, coluna B = tipo (igual ao cabeçalho da aba Equipe).
'   A macro preenche C (responsável) e D (prioridade usada) e monta um resumo em F:G.
'
' Como usar: Alt+F11 > Arquivo > Importar arquivo > escolha este .bas
' Depois rode a macro DistribuirTarefas (Alt+F8).

' Quanto maior, mais a macro respeita a prioridade; quanto menor, mais iguala a quantidade.
Const PESO_PRIORIDADE As Double = 1

Sub DistribuirTarefas()
    Dim wsE As Worksheet, wsT As Worksheet
    Dim ultE As Long, ultT As Long, ultC As Long
    Dim i As Long, r As Long, col As Long, lin As Long
    Dim p As Double, sc As Double, melhorSc As Double, melhorP As Double
    Dim melhor As String, nome As String, tipo As String
    Dim v As Variant, k As Variant, m As Variant
    Dim carga As Object

    Set wsE = ThisWorkbook.Worksheets("Equipe")
    Set wsT = ThisWorkbook.Worksheets("Tarefas")
    Set carga = CreateObject("Scripting.Dictionary")

    ultE = wsE.Cells(wsE.Rows.Count, "A").End(xlUp).Row
    ultC = wsE.Cells(1, wsE.Columns.Count).End(xlToLeft).Column
    ultT = wsT.Cells(wsT.Rows.Count, "A").End(xlUp).Row

    For r = 2 To ultE
        nome = Trim(wsE.Cells(r, 1).Value)
        If nome <> "" Then carga(nome) = 0
    Next r

    wsT.Range("C:D,F:G").ClearContents
    wsT.Range("C1:D1").Value = Array("Responsável", "Prioridade")

    For i = 2 To ultT
        tipo = Trim(wsT.Cells(i, 2).Value)
        col = 0
        If tipo <> "" Then
            m = Application.Match(tipo, wsE.Range(wsE.Cells(1, 1), wsE.Cells(1, ultC)), 0)
            If Not IsError(m) Then col = m
        End If

        melhor = ""
        If col > 1 Then
            For r = 2 To ultE
                nome = Trim(wsE.Cells(r, 1).Value)
                v = Trim(wsE.Cells(r, col).Value)
                If carga.Exists(nome) And v <> "" Then
                    If IsNumeric(v) Then p = CDbl(v) Else p = 3
                    sc = carga(nome) + (p - 1) * PESO_PRIORIDADE
                    If melhor = "" Or sc < melhorSc Or (sc = melhorSc And p < melhorP) Then
                        melhor = nome: melhorSc = sc: melhorP = p
                    End If
                End If
            Next r
        End If

        If melhor = "" Then
            wsT.Cells(i, 3).Value = "SEM RESPONSÁVEL"
            wsT.Cells(i, 3).Font.Color = vbRed
        Else
            wsT.Cells(i, 3).Value = melhor
            wsT.Cells(i, 3).Font.Color = vbBlack
            wsT.Cells(i, 4).Value = melhorP
            carga(melhor) = carga(melhor) + 1
        End If
    Next i

    wsT.Range("F1:G1").Value = Array("Pessoa", "Tarefas")
    lin = 2
    For Each k In carga.Keys
        wsT.Cells(lin, 6).Value = k
        wsT.Cells(lin, 7).Value = carga(k)
        lin = lin + 1
    Next k

    MsgBox "Distribuição concluída!", vbInformation
End Sub
