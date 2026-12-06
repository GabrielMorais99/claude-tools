<#
.SYNOPSIS
Grava, lista ou remove conexões do MongoDB MCP no cofre de credenciais do Windows.

.DESCRIPTION
A URI fica em "Credenciais da Web" (recurso mongodb-mcp), cifrada pelo Windows para o seu usuário.
O lançador mongodb-mcp.js lê de lá e passa só para o processo do MCP. A URI é pedida sem eco,
não vai para o histórico do terminal e não aparece na tela nem em arquivo.
Rode no Windows PowerShell 5.1 (powershell.exe).

.EXAMPLE
.\mongodb-mcp-conexao.ps1 -Nome dev
.\mongodb-mcp-conexao.ps1 -Listar
.\mongodb-mcp-conexao.ps1 -Remover dev
#>
[CmdletBinding(DefaultParameterSetName = "Listar")]
param(
    [Parameter(ParameterSetName = "Gravar", Mandatory = $true)][ValidatePattern('^[A-Za-z0-9._-]{1,64}$')][string]$Nome,
    [Parameter(ParameterSetName = "Listar")][switch]$Listar,
    [Parameter(ParameterSetName = "Remover", Mandatory = $true)][string]$Remover,
    [string]$Recurso = "mongodb-mcp"
)
$ErrorActionPreference = "Stop"
[void][Windows.Security.Credentials.PasswordVault, Windows.Security.Credentials, ContentType = WindowsRuntime]
$vault = New-Object Windows.Security.Credentials.PasswordVault

function Get-Conexoes {
    try { @($vault.FindAllByResource($Recurso)) }
    catch {
        $x = $_.Exception
        while ($x.InnerException) { $x = $x.InnerException }
        if ($x.HResult -eq -2147023728) { @() } else { throw "Não consegui ler o cofre de credenciais (HResult $($x.HResult))." }
    }
}

switch ($PSCmdlet.ParameterSetName) {
    "Gravar" {
        $seguro = Read-Host -AsSecureString "URI do MongoDB para '$Nome' (não aparece na tela)"
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($seguro)
        try {
            $uri = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
            if ($uri -notmatch '^mongodb(\+srv)?://') { throw "A URI precisa começar com mongodb:// ou mongodb+srv://." }
            $existente = Get-Conexoes | Where-Object { $_.UserName -eq $Nome }
            if ($existente) { $vault.Remove($existente) }
            $vault.Add((New-Object Windows.Security.Credentials.PasswordCredential($Recurso, $Nome, $uri)))
            Write-Host "Conexão '$Nome' gravada. Abra uma sessão nova do Claude Code para o MCP carregar."
        }
        finally {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
            Remove-Variable uri -ErrorAction SilentlyContinue
        }
    }
    "Remover" {
        $alvo = Get-Conexoes | Where-Object { $_.UserName -eq $Remover }
        if (-not $alvo) { Write-Host "Não existe conexão '$Remover'."; break }
        $vault.Remove($alvo)
        Write-Host "Conexão '$Remover' removida."
    }
    default {
        $lista = Get-Conexoes
        if (-not $lista) { Write-Host "Nenhuma conexão gravada (recurso $Recurso)."; break }
        foreach ($c in $lista) { Write-Host $c.UserName }
    }
}
