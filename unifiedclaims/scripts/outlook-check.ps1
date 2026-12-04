param([string]$Since='')
# Проверка уведомлений Outlook (отчёты о недоставке, подтверждения доставки, задержки) по отправленным претензиям.
# Читаются «Входящие» всех учётных записей и подключённых ящиков, но только письма за период (быстро, без обхода всего ящика).
# Выход: NOTICE|kind|received(UTC)|topic|subject|details  и  STAT|проверено ящиков|просмотрено писем
[Console]::OutputEncoding=[System.Text.Encoding]::UTF8
$ErrorActionPreference='Continue'
function Say([string]$s){ [Console]::Out.WriteLine($s); [Console]::Out.Flush() }
function Clean([string]$s,[int]$n){ $t=($s -replace '[\r\n|]+',' ').Trim(); if($t.Length -gt $n){ $t=$t.Substring(0,$n) }; return $t }
try { $outlook=New-Object -ComObject Outlook.Application; $ns=$outlook.GetNamespace('MAPI') }
catch { Write-Error 'Не удалось запустить Outlook через COM (нужен классический Outlook).'; exit 1 }

if($Since){ try { $from=[datetime]::SpecifyKind([datetime]::Parse($Since),'Utc').ToLocalTime() } catch { $from=(Get-Date).AddDays(-30) } } else { $from=(Get-Date).AddDays(-30) }
$from=$from.AddHours(-1)
$filter="[ReceivedTime] >= '"+$from.ToString('MM/dd/yyyy HH:mm',[Globalization.CultureInfo]::InvariantCulture)+"'"

$folders=@(); $seen=@{}
try { $f=$ns.GetDefaultFolder(6); $folders+=$f; $seen[[string]$f.StoreID]=1 } catch {}
try { foreach($x in $ns.Accounts){ try { $f=$x.DeliveryStore.GetDefaultFolder(6); if(-not $seen.ContainsKey([string]$f.StoreID)){ $folders+=$f; $seen[[string]$f.StoreID]=1 } } catch {} } } catch {}

$looked=0
foreach($folder in $folders){
  try {
    $items=$folder.Items.Restrict($filter)
    $items.Sort('[ReceivedTime]',$true)
    $n=0
    foreach($item in $items){
      if($n -ge 1500){ break }; $n++; $looked++
      try {
        $cls=[string]$item.MessageClass
        $subj=[string]$item.Subject
        $kind=''
        if($cls -like 'REPORT.*.NDR*' -or $cls -like 'REPORT.*.NRN*' -or $subj -match '^(Undeliverable|Delivery Status Notification \(Failure\)|Недоставлено|Не доставлено|Отчет о недоставке|Отчёт о недоставке|Mail delivery failed|Returned mail)'){ $kind='bounced' }
        elseif($cls -like 'REPORT.*.DR' -or $subj -match '^(Delivered:|Доставлено:)'){ $kind='delivered' }
        elseif($cls -like 'REPORT.*.Delayed*' -or $subj -match '^(Delayed|Задержка доставки)'){ $kind='delayed' }
        if(-not $kind){ continue }
        $topic=[string]$item.ConversationTopic
        $body=''; try { $body=[string]$item.Body } catch {}
        Say ('NOTICE|'+$kind+'|'+$item.ReceivedTime.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss')+'|'+(Clean $topic 200)+'|'+(Clean $subj 200)+'|'+(Clean $body 400))
      } catch {}
    }
  } catch {}
}
Say ('STAT|'+$folders.Count+'|'+$looked)
