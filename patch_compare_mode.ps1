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

function Replace-InBlock([string]$name, [string]$openTag, [string]$closeTag, [string]$old, [string]$new, [string]$label) {
    $bounds = Get-BlockBounds $name $openTag $closeTag
    $start = $bounds[0]
    $end = $bounds[1]
    $block = $script:text.Substring($start, $end - $start)
    $count = ([regex]::Matches($block, [regex]::Escape($old))).Count
    if ($count -ne 1) { throw "Expected 1 match for $label in $name but found $count" }
    $block = $block.Replace($old, $new)
    $script:text = $script:text.Substring(0, $start) + $block + $script:text.Substring($end)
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

function Replace-VariableBlock([string]$name, [string]$old, [string]$new, [string]$label) {
    Replace-InBlock $name '<Variable ' '</Variable>' $old $new $label
}

function Replace-RegexInVariable([string]$name, [string]$pattern, [string]$replacement, [string]$label) {
    $bounds = Get-BlockBounds $name '<Variable ' '</Variable>'
    $start = $bounds[0]
    $end = $bounds[1]
    $block = $script:text.Substring($start, $end - $start)
    $count = ([regex]::Matches($block, $pattern)).Count
    if ($count -ne 1) { throw "Expected 1 regex match for $label in $name but found $count" }
    $block = [regex]::Replace($block, $pattern, $replacement, 1)
    $script:text = $script:text.Substring(0, $start) + $block + $script:text.Substring($end)
}

function Replace-EmbeddedBlock([string]$name, [string]$old, [string]$new, [string]$label) {
    Replace-InBlock $name '<EmbeddedObject>' '</EmbeddedObject>' $old $new $label
}

function Replace-RegexInEmbedded([string]$name, [string]$pattern, [string]$replacement, [string]$label) {
    $bounds = Get-BlockBounds $name '<EmbeddedObject>' '</EmbeddedObject>'
    $start = $bounds[0]
    $end = $bounds[1]
    $block = $script:text.Substring($start, $end - $start)
    $count = ([regex]::Matches($block, $pattern)).Count
    if ($count -ne 1) { throw "Expected 1 regex match for $label in $name but found $count" }
    $block = [regex]::Replace($block, $pattern, $replacement, 1)
    $script:text = $script:text.Substring(0, $start) + $block + $script:text.Substring($end)
}

# Passenger state flag: 0 = Window-First/Ground Floor, 1 = Back-First/First Floor.
$strategyVar = @'
				<Variable Class="PlainVariable">
					<Id>1778000000613</Id>
					<Name><![CDATA[strategyMode]]></Name>
					<X>200</X><Y>230</Y>
					<Label><X>10</X><Y>0</Y></Label>
					<PublicFlag>false</PublicFlag>
					<PresentationFlag>true</PresentationFlag>
					<ShowLabel>true</ShowLabel>
					<Properties SaveInSnapshot="true" Constant="false" AccessType="public" StaticVariable="false">
						<Type><![CDATA[int]]></Type>        
						<InitialValue Class="CodeValue">
							<Code><![CDATA[0]]></Code>
						</InitialValue>
					</Properties>
				</Variable>
'@
if ($text -notmatch '<Name><!\[CDATA\[strategyMode\]\]></Name>') {
    $bounds = Get-BlockBounds 'boardingSeatSlot' '<Variable ' '</Variable>'
    $insertAt = $bounds[1]
    $text = $text.Substring(0, $insertAt) + "`r`n" + $strategyVar + $text.Substring($insertAt)
}

# Helper functions for strategy-aware routing.
$helperFunctions = @'
				<Function AccessType="default" StaticFunction="false">
					<ReturnModificator>RETURNS_VALUE</ReturnModificator>
					<ReturnType><![CDATA[boolean]]></ReturnType>
					<Id>1778000000624</Id>
					<Name><![CDATA[isBackFirstPassenger]]></Name>
					<X>-660</X><Y>1000</Y>
					<Label><X>10</X><Y>0</Y></Label>
					<PublicFlag>false</PublicFlag>
					<PresentationFlag>true</PresentationFlag>
					<ShowLabel>true</ShowLabel>
					<Parameter>
						<Name><![CDATA[ped]]></Name>
						<Type><![CDATA[Agent]]></Type>
					</Parameter>
					<Body><![CDATA[Passenger p = boardingPassengerFromPed(ped);
return p != null && p.strategyMode == 1;]]></Body>
				</Function>
				<Function AccessType="default" StaticFunction="false">
					<ReturnModificator>RETURNS_VALUE</ReturnModificator>
					<ReturnType><![CDATA[boolean]]></ReturnType>
					<Id>1778000000625</Id>
					<Name><![CDATA[isWindowFirstPassenger]]></Name>
					<X>-660</X><Y>1020</Y>
					<Label><X>10</X><Y>0</Y></Label>
					<PublicFlag>false</PublicFlag>
					<PresentationFlag>true</PresentationFlag>
					<ShowLabel>true</ShowLabel>
					<Parameter>
						<Name><![CDATA[ped]]></Name>
						<Type><![CDATA[Agent]]></Type>
					</Parameter>
					<Body><![CDATA[Passenger p = boardingPassengerFromPed(ped);
return p == null || p.strategyMode == 0;]]></Body>
				</Function>
'@
if ($text -notmatch '<Name><!\[CDATA\[isBackFirstPassenger\]\]></Name>') {
    $bounds = Get-BlockBounds 'boardingPassengerFromPed' '<Function ' '</Function>'
    $insertAt = $bounds[1]
    $text = $text.Substring(0, $insertAt) + "`r`n" + $helperFunctions + $text.Substring($insertAt)
}

# Defaults and strategy input behavior.
Replace-RegexInVariable 'boardingMode' '<DefaultValue Class="CodeValue">\s*<Code><!\[CDATA\[0\]\]></Code>\s*</DefaultValue>' '<DefaultValue Class="CodeValue"><Code><![CDATA[2]]></Code></DefaultValue>' 'boardingMode default'
Replace-RegexInVariable 'boardingStrategy' '<DefaultValue Class="CodeValue">\s*<Code><!\[CDATA\["WindowFirst"\]\]></Code>\s*</DefaultValue>' '<DefaultValue Class="CodeValue"><Code><![CDATA["Comparison"]]></Code></DefaultValue>' 'boardingStrategy default'
Replace-FunctionBody 'applyBoardingStrategyInput' @'
if ("Comparison".equals(boardingStrategy) || "CompareBoth".equals(boardingStrategy) || "Compare Both".equals(boardingStrategy) || "Both".equals(boardingStrategy)) {
    boardingStrategy = "Comparison";
    boardingMode = 2;
} else if ("BackFirst".equals(boardingStrategy) || "Back-First".equals(boardingStrategy)) {
    boardingStrategy = "BackFirst";
    boardingMode = 1;
} else {
    boardingStrategy = "WindowFirst";
    boardingMode = 0;
}
'@

Replace-FunctionBody 'resetBoardingRunState' @'
passengerCount_WF = 0;
passengerCount_BF = 0;
boardedCount = 0;
missedCount = 0;
aisleBlockCount = 0;
luggageEventCount = 0;
totalAisleBlockDelay = 0.0;
totalLuggageStorageTime = 0.0;
boardedCount_WF = 0;
boardedCount_BF = 0;
aisleInterference_WF = 0;
aisleInterference_BF = 0;
missedPassengers_WF = 0;
missedPassengers_BF = 0;
totalAisleBlockingDelay_WF = 0.0;
totalAisleBlockingDelay_BF = 0.0;
luggageStorageEvents_WF = 0;
luggageStorageEvents_BF = 0;
resetBoardingStatsWF();
resetBoardingStatsBF();
if (source_WF != null)
    source_WF.set_maxArrivals((boardingMode == 0 || boardingMode == 2) ? totalPassengers : 0);
if (source_BF != null)
    source_BF.set_maxArrivals((boardingMode == 1 || boardingMode == 2) ? totalPassengers : 0);
'@

Replace-EmbeddedBlock 'source_WF' '<Code><![CDATA[boardingMode == 0 ? totalPassengers : 0]]></Code>' '<Code><![CDATA[(boardingMode == 0 || boardingMode == 2) ? totalPassengers : 0]]></Code>' 'source_WF max arrivals'
Replace-EmbeddedBlock 'source_BF' '<Code><![CDATA[boardingMode == 1 ? totalPassengers : 0]]></Code>' '<Code><![CDATA[(boardingMode == 1 || boardingMode == 2) ? totalPassengers : 0]]></Code>' 'source_BF max arrivals'
Replace-EmbeddedBlock 'source_WF' 'p.hasCabinLuggage = uniform(0, 1) < a320LuggageProbability;' "p.strategyMode = 0;`r`np.hasCabinLuggage = uniform(0, 1) < a320LuggageProbability;" 'source_WF strategy tag'
Replace-EmbeddedBlock 'source_BF' 'p.hasCabinLuggage = uniform(0, 1) < a320LuggageProbability;' "p.strategyMode = 1;`r`np.hasCabinLuggage = uniform(0, 1) < a320LuggageProbability;" 'source_BF strategy tag'
Replace-EmbeddedBlock 'source_BF' '<Code><![CDATA[lineEntrance]]></Code>' '<Code><![CDATA[lineEntrance1]]></Code>' 'source_BF line'
Replace-EmbeddedBlock 'source_BF' '<Code><![CDATA[groundFloor]]></Code>' '<Code><![CDATA[firstFloor]]></Code>' 'source_BF level'

# Dynamic first-floor routing for BF passengers through the shared process blocks.
Replace-EmbeddedBlock 'goToArrival' '<Code><![CDATA[lineEntrance]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? lineEntrance1 : lineEntrance]]></Code>' 'goToArrival line'
Replace-EmbeddedBlock 'pedCheckIn' '<Code><![CDATA[queueBeforeControlShape]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? queueBeforeControlShape3 : queueBeforeControlShape]]></Code>' 'pedCheckIn service'
Replace-EmbeddedBlock 'pedCheckIn1' '<Code><![CDATA[queueBeforeControlShape1]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? queueBeforeControlShape4 : queueBeforeControlShape1]]></Code>' 'pedCheckIn1 service'
Replace-EmbeddedBlock 'pedCheckIn2' '<Code><![CDATA[queueBeforeControlShape7]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? queueBeforeControlShape5 : queueBeforeControlShape7]]></Code>' 'pedCheckIn2 service'
Replace-EmbeddedBlock 'goToWaiting' '<Code><![CDATA[waitingNode]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? waitingAreaBeforeGate4 : waitingNode]]></Code>' 'goToWaiting node'
Replace-EmbeddedBlock 'waitAtGate' '<Code><![CDATA[waitingNode]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? waitingAreaBeforeGate4 : waitingNode]]></Code>' 'waitAtGate node'
Replace-EmbeddedBlock 'boardingQueue' '<Code><![CDATA[queueShape]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? gateControlShape : queueShape]]></Code>' 'boardingQueue service'
Replace-EmbeddedBlock 'goToTargetWalk' '<Code><![CDATA[targetWalk]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? targetWalk2 : targetWalk]]></Code>' 'goToTargetWalk line'
Replace-EmbeddedBlock 'goToJetway' '<Code><![CDATA[targetLadder]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? targetLadder1 : targetLadder]]></Code>' 'goToJetway line'
Replace-EmbeddedBlock 'goToJetway' '<Code><![CDATA[ladderNode]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? null : ladderNode]]></Code>' 'goToJetway node'
Replace-EmbeddedBlock 'goToCabin' '<Code><![CDATA[targetDoor]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? targetDoor1 : targetDoor]]></Code>' 'goToCabin line'
Replace-EmbeddedBlock 'goToCabin' '<Code><![CDATA[cabin_aisle_spine]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? cabin_aisle_spine1 : cabin_aisle_spine]]></Code>' 'goToCabin node'
Replace-EmbeddedBlock 'aisleQueueBeforeDoor' '<Code><![CDATA[doorSpacingArea_WF]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped) ? doorSpacingArea_BF1 : doorSpacingArea_WF]]></Code>' 'aisleQueueBeforeDoor node'
Replace-EmbeddedBlock 'doorSpacing_BF' '<Code><![CDATA[doorSpacingArea_BF]]></Code>' '<Code><![CDATA[doorSpacingArea_BF1]]></Code>' 'doorSpacing_BF node'
Replace-EmbeddedBlock 'entry_BF' '<Code><![CDATA[targetDoor]]></Code>' '<Code><![CDATA[targetDoor1]]></Code>' 'entry_BF line'

# Per-passenger routing at the strategy split.
Replace-EmbeddedBlock 'rowBandChoice' '<Code><![CDATA[boardingMode == 0]]></Code>' '<Code><![CDATA[isWindowFirstPassenger(ped)]]></Code>' 'rowBandChoice WF condition'
Replace-EmbeddedBlock 'rowBandChoice' '<Code><![CDATA[boardingMode == 1]]></Code>' '<Code><![CDATA[isBackFirstPassenger(ped)]]></Code>' 'rowBandChoice BF condition'
Replace-InBlock 'connector40' '<Connector>' '</Connector>' '<ItemName><![CDATA[luggage_WF]]></ItemName>' '<ItemName><![CDATA[luggage_BF]]></ItemName>' 'rowBandChoice out2 target'

# Per-passenger event counters.
Replace-RegexInEmbedded 'boardingQueue' 'if \(boardingMode == 0\)\s*passengersJoinedBoardingQueue_WF\+\+;\s*else if \(boardingMode == 1\)\s*passengersJoinedBoardingQueue_BF\+\+;' @'
Passenger p = boardingPassengerFromPed(ped);
if (p != null && p.strategyMode == 1)
    passengersJoinedBoardingQueue_BF++;
else
    passengersJoinedBoardingQueue_WF++;
'@ 'boardingQueue onEnter'
Replace-RegexInEmbedded 'goToTargetWalk' 'if \(boardingMode == 0 && !cabinDoorClosed_WF && boardingStartTime_WF < 0\)\s*boardingStartTime_WF = time\(\);\s*else if \(boardingMode == 1 && !cabinDoorClosed_BF && boardingStartTime_BF < 0\)\s*boardingStartTime_BF = time\(\);\s*if \(boardingMode == 0\)\s*passengersEnteredTargetWalk_WF\+\+;\s*else if \(boardingMode == 1\)\s*passengersEnteredTargetWalk_BF\+\+;' @'
Passenger p = boardingPassengerFromPed(ped);
if (p != null && p.strategyMode == 1) {
    if (!cabinDoorClosed_BF && boardingStartTime_BF < 0)
        boardingStartTime_BF = time();
    passengersEnteredTargetWalk_BF++;
} else {
    if (!cabinDoorClosed_WF && boardingStartTime_WF < 0)
        boardingStartTime_WF = time();
    passengersEnteredTargetWalk_WF++;
}
'@ 'goToTargetWalk onEnter'
Replace-RegexInEmbedded 'goToJetway' 'if \(boardingMode == 0 && !cabinDoorClosed_WF && boardingStartTime_WF < 0\)\s*boardingStartTime_WF = time\(\);\s*else if \(boardingMode == 1 && !cabinDoorClosed_BF && boardingStartTime_BF < 0\)\s*boardingStartTime_BF = time\(\);\s*if \(boardingMode == 0\)\s*passengersEnteredJetway_WF\+\+;\s*else if \(boardingMode == 1\)\s*passengersEnteredJetway_BF\+\+;' @'
Passenger p = boardingPassengerFromPed(ped);
if (p != null && p.strategyMode == 1) {
    if (!cabinDoorClosed_BF && boardingStartTime_BF < 0)
        boardingStartTime_BF = time();
    passengersEnteredJetway_BF++;
} else {
    if (!cabinDoorClosed_WF && boardingStartTime_WF < 0)
        boardingStartTime_WF = time();
    passengersEnteredJetway_WF++;
}
'@ 'goToJetway onEnter'

Replace-FunctionBody 'cutoffAllowsBoarding' @'
Passenger p = boardingPassengerFromPed(ped);
if (p != null && (p.allowedToBoard || p.isInsideCabin))
    return true;
if (p != null)
    return p.strategyMode == 1 ? !bfDoorClosedNow() : !wfDoorClosedNow();
if (boardingMode == 0)
    return !wfDoorClosedNow();
if (boardingMode == 1)
    return !bfDoorClosedNow();
return !wfDoorClosedNow() || !bfDoorClosedNow();
'@
Replace-FunctionBody 'markAllowedInsideCabin' @'
Passenger p = boardingPassengerFromPed(ped);
if (p == null || p.allowedToBoard || p.missedBoarding)
    return;
if (!cutoffAllowsBoarding(p))
    return;

p.allowedToBoard = true;
p.isInsideCabin = true;

if (p.strategyMode == 1) {
    if (boardingStartTime_BF >= 0 && time() <= boardingStartTime_BF + allowedBoardingWindowMinutes) {
        boardedCount_BF++;
        passengersEnteredCabin_BF++;
    }
} else {
    if (boardingStartTime_WF >= 0 && time() <= boardingStartTime_WF + allowedBoardingWindowMinutes) {
        boardedCount_WF++;
        passengersEnteredCabin_WF++;
    }
}
'@
Replace-FunctionBody 'markMissedPassenger' @'
Passenger p = boardingPassengerFromPed(ped);
if (p == null)
    return;
if (p.missedBoarding)
    return;
p.missedBoarding = true;
p.allowedToBoard = false;
p.isInsideCabin = false;
p.wfSuitcaseStorageActive = false;
if (p.strategyMode == 1)
    missedPassengers_BF++;
else
    missedPassengers_WF++;
missedCount++;
wf_storage_suitcase_visual.setVisible(false);
wf_storage_suitcase_visual1.setVisible(false);
p.suitcase_3.setVisible(false);
p.suitcase_4.setVisible(false);
p.suitcase_5.setVisible(false);
p.suitcase_6.setVisible(false);
p.suitcase_7.setVisible(false);
traceln("MISSED_PASSENGER Row=" + p.boardingRow
    + " Slot=" + p.boardingSeatSlot
    + " Time=" + time());
'@
Replace-FunctionBody 'computeBlockingWF' @'
if (ped != null && ped.allowedToBoard && ped.isInsideCabin && !ped.missedBoarding) {
    if (ped.strategyMode == 1) {
        aisleInterference_BF++;
        totalAisleBlockingDelay_BF += Math.max(0.0, ped.wfStorageDelaySeconds);
    } else {
        aisleInterference_WF++;
        totalAisleBlockingDelay_WF += Math.max(0.0, ped.wfStorageDelaySeconds);
    }
    aisleBlockCount++;
    totalAisleBlockDelay += Math.max(0.0, ped.wfStorageDelaySeconds);
}
return 0.0;
'@
Replace-FunctionBody 'statsSelectedStrategy' @'
return boardingMode == 2 ? "Comparison" : (boardingMode == 0 ? "Window-First" : "Back-First");
'@

# BF movement targets now use the first-floor duplicated cabin.
Replace-FunctionBody 'aislePointX_BF' @'
Passenger p = (Passenger) ped;
int idx = min(max(p.boardingRow, 1), 30) - 1;
return cabin_aisle_spine1.getAttractors().get(idx).getX();
'@
Replace-FunctionBody 'aislePointY_BF' @'
Passenger p = (Passenger) ped;
return cabin_aisle_spine1.getY() + cabin_aisle_spine1.getHeight() / 2.0;
'@
Replace-FunctionBody 'sideStepX_BF' @'
Passenger p = (Passenger) ped;
return aislePointX_BF(p);
'@
Replace-FunctionBody 'sideStepY_BF' @'
Passenger p = (Passenger) ped;
int s = (p.boardingSeatSlot % 6 + 6) % 6;
double aisleY = aislePointY_BF(p);
double targetY = (s < 3) ? aisleY + 0.45 : aisleY - 0.45;
double aisleMinY = cabin_aisle_spine1.getY() + 0.25;
double aisleMaxY = cabin_aisle_spine1.getY() + cabin_aisle_spine1.getHeight() - 0.25;
return (targetY >= aisleMinY && targetY <= aisleMaxY) ? targetY : aisleY;
'@

# Strategy-aware final seat attractors.
Replace-FunctionBody 'boardingSeatMarkupAttractorForPed' @'
Passenger p = boardingPassengerFromPed(ped);
if (p == null)
    return left_aisle_seat.getAttractors().get(0);
int r = min(max(p.boardingRow, 1), 30) - 1;
int s = (p.boardingSeatSlot % 6 + 6) % 6;
boolean bf = p.strategyMode == 1;
switch (s) {
    case 0: return (bf ? left_window1 : left_window).getAttractors().get(r);
    case 1: return (bf ? left_middle1 : left_middle).getAttractors().get(r);
    case 2: return (bf ? left_aisle_seat1 : left_aisle_seat).getAttractors().get(r);
    case 3: return (bf ? right_aisle_seat1 : right_aisle_seat).getAttractors().get(r);
    case 4: return (bf ? right_middle1 : right_middle).getAttractors().get(r);
    default: return (bf ? right_window1 : right_window).getAttractors().get(r);
}
'@
Replace-FunctionBody 'boardingSeatPedArea' @'
Main m = (Main) getOwner();
int s = (boardingSeatSlot % 6 + 6) % 6;
boolean bf = strategyMode == 1;
switch (s) {
    case 0: return bf ? m.left_window1 : m.left_window;
    case 1: return bf ? m.left_middle1 : m.left_middle;
    case 2: return bf ? m.left_aisle_seat1 : m.left_aisle_seat;
    case 3: return bf ? m.right_aisle_seat1 : m.right_aisle_seat;
    case 4: return bf ? m.right_middle1 : m.right_middle;
    default: return bf ? m.right_window1 : m.right_window;
}
'@
Replace-FunctionBody 'boardingSeatMarkupAttractor' @'
int r = min(max(boardingRow, 1), 30) - 1;
Main m = (Main) getOwner();
int s = (boardingSeatSlot % 6 + 6) % 6;
boolean bf = strategyMode == 1;
switch (s) {
    case 0: return (bf ? m.left_window1 : m.left_window).getAttractors().get(r);
    case 1: return (bf ? m.left_middle1 : m.left_middle).getAttractors().get(r);
    case 2: return (bf ? m.left_aisle_seat1 : m.left_aisle_seat).getAttractors().get(r);
    case 3: return (bf ? m.right_aisle_seat1 : m.right_aisle_seat).getAttractors().get(r);
    case 4: return (bf ? m.right_middle1 : m.right_middle).getAttractors().get(r);
    default: return (bf ? m.right_window1 : m.right_window).getAttractors().get(r);
}
'@

# Suitcase storing visual uses duplicate visual on BF side.
Replace-FunctionBody 'wfApplySuitcaseStoragePose' @'
if (p == null || !wfHasCabinLuggage(p))
    return;

double k = max(0, min(1, progress));
int slot = (p.boardingSeatSlot % 6 + 6) % 6;

double carryOnScale = 0.85;
double startX = -0.45;
double startY = 1.35;
double startZ = 0.15;

double endX = p.wfBinHadSpace ? 1.55 : 1.25;
double endY = slot < 3 ? 0.25 : -0.25;
double endZ = p.wfBinHadSpace ? 72.0 : 62.0;
double localX = startX + (endX - startX) * k;
double localY = startY + (endY - startY) * k;
double localZ = startZ + (endZ - startZ) * k;
double storeRotation = (slot < 3 ? PI / 2 : -PI / 2) * k;

p.suitcase_3.setVisible(false);
p.suitcase_4.setVisible(false);
p.suitcase_5.setVisible(false);
p.suitcase_6.setVisible(false);
p.suitcase_7.setVisible(false);

double r = p.getRotation();
double worldX = p.getX() + localX * cos(r) - localY * sin(r);
double worldY = p.getY() + localX * sin(r) + localY * cos(r);
double worldZ = p.getZ() + localZ;

if (p.strategyMode == 1) {
    wf_storage_suitcase_visual1.setVisible(true);
    wf_storage_suitcase_visual1.setScale(carryOnScale);
    wf_storage_suitcase_visual1.setRotation(r + storeRotation);
    wf_storage_suitcase_visual1.setPos(worldX, worldY, worldZ);
} else {
    wf_storage_suitcase_visual.setVisible(true);
    wf_storage_suitcase_visual.setScale(carryOnScale);
    wf_storage_suitcase_visual.setRotation(r + storeRotation);
    wf_storage_suitcase_visual.setPos(worldX, worldY, worldZ);
}

double logX = p.strategyMode == 1 ? wf_storage_suitcase_visual1.getX() : wf_storage_suitcase_visual.getX();
double logY = p.strategyMode == 1 ? wf_storage_suitcase_visual1.getY() : wf_storage_suitcase_visual.getY();
double logZ = p.strategyMode == 1 ? wf_storage_suitcase_visual1.getZ() : wf_storage_suitcase_visual.getZ();

if (logNow) {
    traceln("SUITCASE_WORLD Row=" + p.boardingRow + " Slot=" + slot
        + " X=" + logX
        + " Y=" + logY
        + " Z=" + logZ
        + " LocalZ=" + localZ
        + " Scale=" + carryOnScale
        + " Progress=" + k
        + " Time=" + time());
}

if (k >= 1 && !p.wfSuitcaseLiftLogged) {
    p.wfSuitcaseLiftLogged = true;
    traceln("SUITCASE_LIFTED Row=" + p.boardingRow + " Slot=" + slot
        + " X=" + logX
        + " Y=" + logY
        + " Z=" + logZ
        + " LocalZ=" + localZ
        + " Scale=" + carryOnScale
        + " Time=" + time());
}
'@
Replace-FunctionBody 'wfHideSuitcase' @'
if (p == null)
    return;
boolean hadLuggage = wfHasCabinLuggage(p);
if (hadLuggage)
    wfApplySuitcaseStoragePose(p, 1.0, true);
if (hadLuggage && p.wfSuitcaseStorageActive && p.allowedToBoard
        && p.isInsideCabin && !p.missedBoarding && p.wfSuitcaseLiftStartTime > 0) {
    double elapsedSeconds = Math.max(0.0, (time() - p.wfSuitcaseLiftStartTime) / second());
    if (p.strategyMode == 1) {
        totalLuggageStorageTime_BF += elapsedSeconds;
        luggageStorageEvents_BF++;
    } else {
        totalLuggageStorageTime_WF += elapsedSeconds;
        luggageStorageEvents_WF++;
    }
    totalLuggageStorageTime += elapsedSeconds;
    luggageEventCount++;
}
p.wfSuitcaseStorageActive = false;
p.suitcase_3.setScale(0.85);
p.suitcase_3.setRotation(0.0);
p.suitcase_3.setVisible(false);
p.suitcase_4.setScale(0.85);
p.suitcase_4.setRotation(0.0);
p.suitcase_4.setVisible(false);
p.suitcase_5.setScale(0.85);
p.suitcase_5.setRotation(0.0);
p.suitcase_5.setVisible(false);
p.suitcase_6.setScale(0.85);
p.suitcase_6.setRotation(0.0);
p.suitcase_6.setVisible(false);
p.suitcase_7.setScale(0.85);
p.suitcase_7.setRotation(0.0);
p.suitcase_7.setVisible(false);
wf_storage_suitcase_visual.setVisible(false);
wf_storage_suitcase_visual1.setVisible(false);
p.hasCabinLuggage = false;
p.wfSuitcaseLiftStartTime = 0.0;
p.wfSuitcaseLastTraceTime = -1.0;
traceln("SUITCASE_HIDDEN Row=" + p.boardingRow
    + " Slot=" + p.boardingSeatSlot
    + " Time=" + time());
'@

Replace-FunctionBody 'recordBoardingRunResult' @'
if (strategy == 0) {
    if (boardingExportRecorded_WF || boardingStartTime_WF < 0)
        return;
    boardingExportRecorded_WF = true;
    boardingExportRunCounter++;
    String runDate = new java.text.SimpleDateFormat("yyyy-MM-dd HH:mm:ss").format(new java.util.Date());
    int boarded = seatedCount_WF;
    int missed = Math.max(0, totalPassengers - boarded);
    boardingExportRows.add(new String[] {
        "" + boardingExportRunCounter,
        "Window-First",
        statsCsvFmt(allowedBoardingWindowMinutes),
        "" + boarded,
        "" + missed,
        statsCsvFmt(boarded * 100.0 / totalPassengers),
        "" + aisleInterference_WF,
        statsCsvFmt(aisleInterference_WF == 0 ? 0 : totalAisleBlockingDelay_WF / aisleInterference_WF),
        "" + luggageStorageEvents_WF,
        statsCsvFmt(luggageStorageEvents_WF == 0 ? 0 : totalLuggageStorageTime_WF / luggageStorageEvents_WF),
        "" + totalPassengers,
        runDate,
        ""
    });
} else if (strategy == 1) {
    if (boardingExportRecorded_BF || boardingStartTime_BF < 0)
        return;
    boardingExportRecorded_BF = true;
    boardingExportRunCounter++;
    String runDate = new java.text.SimpleDateFormat("yyyy-MM-dd HH:mm:ss").format(new java.util.Date());
    int boarded = seatedCount_BF;
    int missed = Math.max(0, totalPassengers - boarded);
    boardingExportRows.add(new String[] {
        "" + boardingExportRunCounter,
        "Back-First",
        statsCsvFmt(allowedBoardingWindowMinutes),
        "" + boarded,
        "" + missed,
        statsCsvFmt(boarded * 100.0 / totalPassengers),
        "" + aisleInterference_BF,
        statsCsvFmt(aisleInterference_BF == 0 ? 0 : totalAisleBlockingDelay_BF / aisleInterference_BF),
        "" + luggageStorageEvents_BF,
        statsCsvFmt(luggageStorageEvents_BF == 0 ? 0 : totalLuggageStorageTime_BF / luggageStorageEvents_BF),
        "" + totalPassengers,
        runDate,
        ""
    });
}
'@

# Make duplicate seated visuals BF-only and original seated visuals WF-only.
$marker = '<Name><![CDATA[seatedPassengers_WF_visuals1]]></Name>'
$idx = $text.IndexOf($marker)
if ($idx -lt 0) { throw 'Cannot find seatedPassengers_WF_visuals1 marker' }
$before = $text.Substring(0, $idx)
$after = $text.Substring($idx)
$pattern = '<VisibleCode><!\[CDATA\[\(seatedVisible_WF != null && seatedVisible_WF\[(\d+)\]\[(\d+)\]\) \|\| \(seatedVisible_BF != null && seatedVisible_BF\[\d+\]\[\d+\]\)\]\]></VisibleCode>'
$before = [regex]::Replace($before, $pattern, '<VisibleCode><![CDATA[(seatedVisible_WF != null && seatedVisible_WF[$1][$2])]]></VisibleCode>')
$after = [regex]::Replace($after, $pattern, '<VisibleCode><![CDATA[(seatedVisible_BF != null && seatedVisible_BF[$1][$2])]]></VisibleCode>')
$text = $before + $after

# Hide both detached luggage visuals wherever one is explicitly hidden.
$text = $text.Replace("wf_storage_suitcase_visual.setVisible(false);`r`nwf_storage_suitcase_visual1.setVisible(false);`r`nwf_storage_suitcase_visual1.setVisible(false);", "wf_storage_suitcase_visual.setVisible(false);`r`nwf_storage_suitcase_visual1.setVisible(false);")

Set-Content -LiteralPath $path -Value $text -Encoding UTF8
[xml]$null = Get-Content -LiteralPath $path -Raw
Write-Output 'XML_OK'
