$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Open('c:\personal website\SecretLoveSite_PRD.docx')
$text = $doc.Content.Text
$text | Out-File -FilePath 'c:\personal website\prd_text.txt' -Encoding UTF8
$doc.Close()
$word.Quit()
