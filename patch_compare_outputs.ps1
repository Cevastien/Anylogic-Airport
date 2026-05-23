$path = 'Airport_Road.alp'
$text = Get-Content -LiteralPath $path -Raw

function Get-BlockBounds([string]$name, [string]$openTag, [string]$closeTag) {
    $nameTag = "<Name><![CDATA[$name]]></Name>"
    $namePos = $script:text.IndexOf($nameTag)
    if ($namePos -lt 0) { throw "Cannot find block name $name" }
    $start = $script:text.LastIndexOf($openTag, $namePos)
    if ($start -lt 0) { throw "Cannot find start tag $openTag for $name" }
    $end = $script:text.IndexOf($closeTag, $namePos)
    if ($end -lt 0) { throw "Cannot find end tag $closeTag for $name" }
    $end += $closeTag.Length
    return @($start, $end)
}

function Replace-FunctionBody([string]$name, [string]$newBody) {
    $bounds = Get-BlockBounds $name '<Function ' '</Function>'
    $start = $bounds[0]
    $end = $bounds[1]
    $block = $script:text.Substring($start, $end - $start)
    $pattern = '<Body><!\[CDATA\[(?s:.*?)\]\]></Body>'
    if (-not [regex]::IsMatch($block, $pattern)) { throw "No function body found for $name" }
    $block = [regex]::Replace($block, $pattern, '<Body><![CDATA[' + $newBody + ']]></Body>', 1)
    $script:text = $script:text.Substring(0, $start) + $block + $script:text.Substring($end)
}

function Replace-OutputCode([string]$name, [string]$newCode) {
    $bounds = Get-BlockBounds $name '<Output>' '</Output>'
    $start = $bounds[0]
    $end = $bounds[1]
    $block = $script:text.Substring($start, $end - $start)
    $pattern = '<Value Class="CodeValue">\s*<Code><!\[CDATA\[(?s:.*?)\]\]></Code>\s*</Value>'
    if (-not [regex]::IsMatch($block, $pattern)) { throw "No output value found for $name" }
    $block = [regex]::Replace($block, $pattern, '<Value Class="CodeValue"><Code><![CDATA[' + $newCode + ']]></Code></Value>', 1)
    $script:text = $script:text.Substring(0, $start) + $block + $script:text.Substring($end)
}

function New-OutputBlock([long]$id, [string]$name, [string]$type, [string]$code, [int]$y) {
    return @"
				<Output>
					<Id>$id</Id>
					<Name><![CDATA[$name]]></Name>
					<X>-980</X><Y>$y</Y>
					<Label><X>15</X><Y>0</Y></Label>
					<PublicFlag>false</PublicFlag>
					<PresentationFlag>true</PresentationFlag>
					<ShowLabel>true</ShowLabel>
					<Type><![CDATA[$type]]></Type>
					<UnitType><![CDATA[NONE]]></UnitType>
					<Value Class="CodeValue">
						<Code><![CDATA[$code]]></Code>
					</Value>
					<ComputationMoment>ON_SIMULATION_END</ComputationMoment>
					<ComputationTimeCode Class="CodeUnitValue">
						<Code><![CDATA[]]></Code>
						<Unit Class="TimeUnits"><![CDATA[SECOND]]></Unit>
					</ComputationTimeCode>
					<ComputationDate>1491033600000</ComputationDate>
				</Output>
"@
}

function New-RunConfigOutput([long]$id, [string]$name) {
    return @"
    		<RunConfigurationOutput>
				<Id>$id</Id>
				<Name><![CDATA[$name]]></Name>
				<OutputReference>
					<PackageName><![CDATA[airport]]></PackageName>
					<ClassName><![CDATA[Main]]></ClassName>
					<ItemName><![CDATA[$name]]></ItemName>
				</OutputReference>
    		</RunConfigurationOutput>
"@
}

Replace-FunctionBody 'statsBoardingTimeWF' @'
if (boardingStartTime_WF < 0)
    return 0;
if (boardingEndTime_WF > 0)
    return Math.max(0.0, boardingEndTime_WF - boardingStartTime_WF);
return (boardingMode == 0 || boardingMode == 2) ? Math.max(0.0, time() - boardingStartTime_WF) : 0;
'@

Replace-FunctionBody 'statsBoardingTimeBF' @'
if (boardingStartTime_BF < 0)
    return 0;
if (boardingEndTime_BF > 0)
    return Math.max(0.0, boardingEndTime_BF - boardingStartTime_BF);
return (boardingMode == 1 || boardingMode == 2) ? Math.max(0.0, time() - boardingStartTime_BF) : 0;
'@

Replace-FunctionBody 'statsSelectedBoardingTime' @'
return boardingMode == 2 ? Math.max(statsBoardingTimeWF(), statsBoardingTimeBF())
    : (boardingMode == 0 ? statsBoardingTimeWF() : statsBoardingTimeBF());
'@

Replace-FunctionBody 'statsSelectedAverageBoardingTime' @'
return boardingMode == 2
    ? (statsAverageBoardingTimeWF() + statsAverageBoardingTimeBF()) / 2.0
    : (boardingMode == 0 ? statsAverageBoardingTimeWF() : statsAverageBoardingTimeBF());
'@

Replace-FunctionBody 'statsSelectedAisleBlocking' @'
return boardingMode == 2 ? aisleInterference_WF + aisleInterference_BF
    : (boardingMode == 0 ? aisleInterference_WF : aisleInterference_BF);
'@

Replace-FunctionBody 'statsSelectedAverageAisleBlocking' @'
if (boardingMode == 2) {
    int n = aisleInterference_WF + aisleInterference_BF;
    return n == 0 ? 0.0 : (totalAisleBlockingDelay_WF + totalAisleBlockingDelay_BF) / n;
}
return boardingMode == 0 ? statsAverageAisleBlockingWF() : statsAverageAisleBlockingBF();
'@

Replace-FunctionBody 'statsSelectedSeatedPassengers' @'
return boardingMode == 2 ? seatedCount_WF + seatedCount_BF
    : (boardingMode == 0 ? seatedCount_WF : seatedCount_BF);
'@

Replace-FunctionBody 'statsBoardedPassengersWF' @'
return seatedCount_WF;
'@

Replace-FunctionBody 'statsBoardedPassengersBF' @'
return seatedCount_BF;
'@

Replace-FunctionBody 'statsSelectedMissedPassengers' @'
return boardingMode == 2
    ? Math.max(0, 2 * totalPassengers - seatedCount_WF - seatedCount_BF)
    : Math.max(0, totalPassengers - (boardingMode == 0 ? seatedCount_WF : seatedCount_BF));
'@

Replace-FunctionBody 'statsSelectedLuggageEvents' @'
return boardingMode == 2 ? luggageStorageEvents_WF + luggageStorageEvents_BF
    : (boardingMode == 0 ? luggageStorageEvents_WF : luggageStorageEvents_BF);
'@

Replace-FunctionBody 'statsSelectedAverageLuggageStorageTime' @'
if (boardingMode == 2) {
    int n = luggageStorageEvents_WF + luggageStorageEvents_BF;
    return n == 0 ? 0.0 : (totalLuggageStorageTime_WF + totalLuggageStorageTime_BF) / n;
}
return boardingMode == 0 ? statsAverageLuggageStorageTimeWF() : statsAverageLuggageStorageTimeBF();
'@

Replace-FunctionBody 'statsSelectedWaitingAtCutoff' @'
return boardingMode == 2 ? waitingAtCutoff_WF + waitingAtCutoff_BF
    : (boardingMode == 0 ? waitingAtCutoff_WF : waitingAtCutoff_BF);
'@

Replace-FunctionBody 'statsSelectedBoardingEfficiency' @'
return boardingMode == 2
    ? 100.0 * (seatedCount_WF + seatedCount_BF) / Math.max(1, 2 * totalPassengers)
    : 100.0 * (boardingMode == 0 ? seatedCount_WF : seatedCount_BF) / Math.max(1, totalPassengers);
'@

$winnerFunction = @'
				<Function AccessType="default" StaticFunction="false">
					<ReturnModificator>RETURNS_VALUE</ReturnModificator>
					<ReturnType><![CDATA[String]]></ReturnType>
					<Id>1779900012990</Id>
					<Name><![CDATA[statsComparisonWinner]]></Name>
					<X>-980</X><Y>1040</Y>
					<Label><X>10</X><Y>0</Y></Label>
					<PublicFlag>false</PublicFlag>
					<PresentationFlag>true</PresentationFlag>
					<ShowLabel>true</ShowLabel>
					<Body><![CDATA[int wfBoarded = statsBoardedPassengersWF();
int bfBoarded = statsBoardedPassengersBF();
if (wfBoarded > bfBoarded) return "Window-First";
if (bfBoarded > wfBoarded) return "Back-First";
int wfMissed = Math.max(0, totalPassengers - wfBoarded);
int bfMissed = Math.max(0, totalPassengers - bfBoarded);
if (wfMissed < bfMissed) return "Window-First";
if (bfMissed < wfMissed) return "Back-First";
if (aisleInterference_WF < aisleInterference_BF) return "Window-First";
if (aisleInterference_BF < aisleInterference_WF) return "Back-First";
double wfDelay = statsAverageAisleBlockingWF();
double bfDelay = statsAverageAisleBlockingBF();
if (wfDelay < bfDelay) return "Window-First";
if (bfDelay < wfDelay) return "Back-First";
return "Tie";]]></Body>
				</Function>
'@
if ($text -notmatch '<Name><!\[CDATA\[statsComparisonWinner\]\]></Name>') {
    $bounds = Get-BlockBounds 'statsSelectedStrategy' '<Function ' '</Function>'
    $text = $text.Substring(0, $bounds[1]) + "`r`n" + $winnerFunction + $text.Substring($bounds[1])
}

Replace-OutputCode 'boardedPassengers' 'statsSelectedSeatedPassengers()'
Replace-OutputCode 'missedPassengers' 'statsSelectedMissedPassengers()'
Replace-OutputCode 'boardingEfficiency' 'statsSelectedBoardingEfficiency()'
Replace-OutputCode 'aisleBlockingCount' 'statsSelectedAisleBlocking()'
Replace-OutputCode 'averageAisleBlockingDelay' 'statsSelectedAverageAisleBlocking()'
Replace-OutputCode 'luggageStorageEvents' 'statsSelectedLuggageEvents()'
Replace-OutputCode 'averageLuggageStorageTime' 'statsSelectedAverageLuggageStorageTime()'
Replace-OutputCode 'strategyResult' 'boardingMode == 2 ? ("WF: " + statsBoardedPassengersWF() + " boarded, " + Math.max(0, totalPassengers - statsBoardedPassengersWF()) + " missed | BF: " + statsBoardedPassengersBF() + " boarded, " + Math.max(0, totalPassengers - statsBoardedPassengersBF()) + " missed | Winner: " + statsComparisonWinner()) : (statsSelectedStrategy() + ": " + statsSelectedSeatedPassengers() + " boarded, " + statsSelectedMissedPassengers() + " missed")'

$newOutputs = @(
    @{n='windowFirst_totalBoardingTime'; t='double'; c='statsBoardingTimeWF()'},
    @{n='backFirst_totalBoardingTime'; t='double'; c='statsBoardingTimeBF()'},
    @{n='windowFirst_boardedPassengers'; t='int'; c='statsBoardedPassengersWF()'},
    @{n='backFirst_boardedPassengers'; t='int'; c='statsBoardedPassengersBF()'},
    @{n='windowFirst_missedPassengers'; t='int'; c='Math.max(0, totalPassengers - statsBoardedPassengersWF())'},
    @{n='backFirst_missedPassengers'; t='int'; c='Math.max(0, totalPassengers - statsBoardedPassengersBF())'},
    @{n='windowFirst_boardingEfficiency'; t='double'; c='statsBoardingEfficiencyWF()'},
    @{n='backFirst_boardingEfficiency'; t='double'; c='statsBoardingEfficiencyBF()'},
    @{n='windowFirst_aisleBlockingCount'; t='int'; c='aisleInterference_WF'},
    @{n='backFirst_aisleBlockingCount'; t='int'; c='aisleInterference_BF'},
    @{n='windowFirst_averageAisleBlockingDelay'; t='double'; c='statsAverageAisleBlockingWF()'},
    @{n='backFirst_averageAisleBlockingDelay'; t='double'; c='statsAverageAisleBlockingBF()'},
    @{n='windowFirst_luggageStorageEvents'; t='int'; c='luggageStorageEvents_WF'},
    @{n='backFirst_luggageStorageEvents'; t='int'; c='luggageStorageEvents_BF'},
    @{n='windowFirst_averageLuggageStorageTime'; t='double'; c='statsAverageLuggageStorageTimeWF()'},
    @{n='backFirst_averageLuggageStorageTime'; t='double'; c='statsAverageLuggageStorageTimeBF()'},
    @{n='comparisonWinner'; t='String'; c='statsComparisonWinner()'}
)

if ($text -notmatch '<Name><!\[CDATA\[windowFirst_boardedPassengers\]\]></Name>') {
    $insert = ""
    $id = 1779900013000
    $y = 1370
    foreach ($o in $newOutputs) {
        $insert += New-OutputBlock $id $o.n $o.t $o.c $y
        $id++
        $y += 30
    }
    $strategyBounds = Get-BlockBounds 'strategyResult' '<Output>' '</Output>'
    $text = $text.Substring(0, $strategyBounds[1]) + "`r`n" + $insert + $text.Substring($strategyBounds[1])
}

if ($text -notmatch '<RunConfigurationOutput>[\s\S]*?<Name><!\[CDATA\[windowFirst_boardedPassengers\]\]></Name>') {
    $insert = ""
    $id = 1779900017300
    foreach ($o in $newOutputs) {
        $insert += New-RunConfigOutput $id $o.n
        $id++
    }
    $anchor = '<Name><![CDATA[boardingEfficiencyOverTime]]></Name>'
    $a = $text.IndexOf($anchor)
    if ($a -lt 0) { throw 'Cannot find RunConfiguration output anchor boardingEfficiencyOverTime' }
    $outEnd = $text.IndexOf('</Outputs>', $a)
    if ($outEnd -lt 0) { throw 'Cannot find RunConfiguration Outputs end' }
    $text = $text.Substring(0, $outEnd) + $insert + $text.Substring($outEnd)
}

Set-Content -LiteralPath $path -Value $text -Encoding UTF8
[xml]$null = Get-Content -LiteralPath $path -Raw
Write-Output 'XML_OK'
