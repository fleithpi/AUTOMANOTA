#Requires AutoHotkey v2.0

^!n:: {
    baseDir := A_ScriptDir
    scriptPath := baseDir "\processar_notas.py"
    saidaDir := baseDir "\saida"

    if !FileExist(scriptPath) {
        MsgBox("Arquivo processar_notas.py não encontrado em:`n" baseDir, "Erro", "Iconx")
        return
    }

    ToolTip("Lendo notas fiscais com IA... Aguarde.")
    exitCode := RunWait('python "' scriptPath '"', baseDir, "Hide")
    ToolTip()

    if (exitCode = 0) {
        resposta := MsgBox("Processamento concluído!`nDeseja abrir a pasta da planilha?", "Sucesso", "YesNo Iconi")
        if (resposta = "Yes") {
            Run('explorer.exe "' saidaDir '"')
        }
    } else {
        MsgBox("Falha na execução (código " exitCode "). Verifique saida\execucao.log.", "Erro", "Iconx")
    }
}