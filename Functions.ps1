function Invoke-Mermaid {
    param (
        [Parameter(Mandatory)] $InputFile,
        [Parameter(Mandatory)] $OutputFile,

        [Parameter(ValueFromRemainingArguments = $true)]
        [string[]]$ArgumentList
    )

    $null | npx --yes mmdc -i $InputFile -o $OutputFile @ArgumentList
}
