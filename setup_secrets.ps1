# .env 의 값과 자격사항 표를 GitHub Actions Secret 으로 등록한다. 값은 화면에 출력하지 않는다.
$repo = "sohyang00/gonggo-moa"
$values = @{}
Get-Content "$PSScriptRoot\.env" -Encoding UTF8 | ForEach-Object {
    $name, $value = $_ -split "=", 2
    if ($value) { $values[$name.Trim([char]0xFEFF, " ")] = $value.Trim().Trim('"', "'") }
}
foreach ($name in "ALIO_SERVICE_KEY", "MAIL_ADDRESS", "MAIL_APP_PASSWORD", "MAIL_TO", "NOTION_TOKEN", "NOTION_DATABASE_ID") {
    if ($values[$name]) { gh secret set $name -R $repo --body $values[$name] }
}
$spec = $values["SPEC_FILE"]
if ($spec -and (Test-Path -LiteralPath $spec)) {
    # 표의 줄만 올린다.
    $table = (Get-Content -LiteralPath $spec -Encoding UTF8 | Where-Object { $_.StartsWith("|") }) -join "`n"
    gh secret set SPEC_TABLE -R $repo --body $table
}