Attribute VB_Name = "CMMDataGenerator"
Option Explicit

'===============================================================
' CMM DATA GENERATOR - schedule + feature data + final format
'
' Run:  GenerateCMMDataset
'
' ONE macro that builds, for Transmission (TMH) and/or Clutch (CLH):
'   1. the measurement schedule  (date, time, die, machining date,
'      machine/fixture of each operation, DMC / bench number)
'   2. the feature results for every part (with minimum Cpk,
'      tier table, TP groups, fixture trends, machine diameters)
'   3. a sheet in the FINAL FORMAT:
'        Date | Time | DIE NUMBER | MC_DATE | OP30 (TMH only) | OP20 |
'        OP10 | BENCHNUMBER | Labels | feature columns ...
'        rows 2-4 = Nominal / Upper Tol / Lower Tol, then one row
'        per part ("Part 1", "Part 2", ...)
'
' SCHEDULE RULES
'   - Per day, 6 transmissions (OP30.1-6) then 6 clutches (OP20.1-6),
'     machines in random order each day.
'   - The last-op fixture (F1/F2) is the same for the whole day and
'     alternates every day, weekends included.
'   - Each program is at least MIN_GAP_MIN long, then a changeover:
'     5-15 min on day shift, 5-30 min on night shift (from 19:00).
'     Late clutches run past midnight and get the next date, but keep
'     the production day as MC_DATE.
'   - Upstream machines/fixtures (OP20/OP10 for TMH, OP10 for CLH)
'     are fully random for each part.
'   - DMC (= BENCHNUMBER) = prefix + die + cast date (DDMYY) + 4 digits.
'     The cast date is 7-14 days before measurement; the month is
'     1-9, then O, X, Y for Oct, Nov, Dec.
'
' FEATURE RULES
'   - Every result stays inside its tolerance.
'   - You enter a MINIMUM Cpk. Each feature gets its own Cpk between
'     the minimum and (minimum + CPK_SPREAD); data are re-drawn until
'     the Cpk calculated from the generated parts reaches it.
'   - TIER_TABLE lowers the Cpk for tight tolerance bands.
'   - TP groups: a row ending in DRF with X/Y/Z zero-tolerance rows
'     above it (same name apart from the last word). The axes are
'     generated and TP = 2 * SQR(dev1^2 + dev2^2 + ...).
'   - Fixture trends: each fixture follows its own calendar regimes (steady for weeks or slowly drifting, with resets), or one fixed offset; and
'     machine-specific averages for diameter features (last word D).
'   - Results are rounded to OUTPUT_DECIMALS.
'   - Nothing is written unless the whole run finishes.
'===============================================================

' ---------- Schedule settings ----------
Private Const START_TIME As String = "08:00"     ' nominal first transmission
Private Const START_JITTER_MIN As Long = 10      ' first sample = START_TIME +/- this many minutes
Private Const MIN_GAP_MIN As Long = 90           ' minimum program length (minutes)
Private Const MAX_GAP_MIN As Long = 100          ' maximum program length (minutes)
Private Const MIN_CHANGEOVER_MIN As Long = 5     ' day shift: min time to load next part
Private Const MAX_CHANGEOVER_MIN As Long = 15    ' day shift: max time to load next part
Private Const NIGHT_START As String = "19:00"    ' night shift starts
Private Const NIGHT_END As String = "07:00"      ' night shift ends (next morning)
Private Const NIGHT_MIN_CHANGEOVER As Long = 5   ' night shift: min time to load next part
Private Const NIGHT_MAX_CHANGEOVER As Long = 30  ' night shift: max time to load next part
Private Const MIN_CAST_DAYS As Long = 7          ' cast date is at least this many days before measurement
Private Const MAX_CAST_DAYS As Long = 14         ' ... and at most this many days before
Private Const TMH_PREFIX As String = "50910401"  ' DMC prefix, transmission
Private Const CLH_PREFIX As String = "50910701"  ' DMC prefix, clutch
Private Const TMH_DIES As String = "04,05,06,07,08,09"   ' transmission die numbers
Private Const CLH_DIES As String = "01,03,04,05,06"      ' clutch die numbers
Private Const DIE_CHANGE_CHANCE As Double = 0.05 ' chance a part uses a different die than the day's (0 = never)
Private Const FIRST_FIXTURE As Long = 1          ' last-op fixture used on the first day (1 or 2)

' Machine counts
Private Const TMH_OP30_MACHINES As Long = 6
Private Const TMH_OP20_MACHINES As Long = 4
Private Const TMH_OP10_MACHINES As Long = 4
Private Const CLH_OP20_MACHINES As Long = 6
Private Const CLH_OP10_MACHINES As Long = 3

' ---------- Output settings ----------
Private Const TMH_OUTPUT_SHEET As String = "TMH Data"
Private Const CLH_OUTPUT_SHEET As String = "CLH Data"
Private Const TMH_CHECK_SHEET As String = "TMH Check"   ' check report for the transmission data
Private Const CLH_CHECK_SHEET As String = "CLH Check"   ' check report for the clutch data
Private Const TREND_FLAT_LIMIT As Double = 1#           ' run change below this many sigma is reported as "Flat"
Private Const MC_DATE_FORMAT As String = "dd\/mm\/yy"   ' MC_DATE is written as text in this format

' ---------- Feature data settings ----------
Private Const POSITION_MULTIPLIER As Double = 2#
' TP groups: each axis is built from physical error sources, each sized as a share
' of the radius budget (TP tolerance / POSITION_MULTIPLIER, e.g. 0.025 for a 0.05 TP).
' TP is then calculated from the axes. Change the shares to change the picture.
Private Const TP_SHARE_FIXTURE As Double = 0.4     ' fixture locating (pins, pads, clamping): fixed offset per machine+fixture, random direction
Private Const TP_SHARE_MACHINE As Double = 0.2     ' machine (spindle alignment, tool length/runout): fixed offset per machine, shared by both fixtures
Private Const TP_SHARE_DRIFT As Double = 0.2       ' tool wear + thermal growth: slow changes per machine
Private Const TP_WEAR_PART As Double = 0.6         ' part of TP_SHARE_DRIFT that is tool wear (the rest is thermal, through the day)
Private Const TP_TOOL_LIFE_MIN As Long = 15        ' days between tool changes (wear builds up, then jumps back at a change)
Private Const TP_TOOL_LIFE_MAX As Long = 45
Private Const TP_MIN_NOISE As Double = 0.03        ' part-to-part noise is never below this share of the radius budget (CMM repeatability, chips, casting)
' Part-to-part noise is whatever is left: sized so the worst machine+fixture meets the
' Cpk target. If even the smallest noise cannot meet it, the fixed sources are scaled back.
' Fixed offsets are drawn at 50-100% of their share.
Private Const TP_TARGET_SPREAD As Double = 0.3     ' TP Cpk target = minimum .. minimum + this
Private Const TP_CPK_BAND As Double = 0.6          ' TP accepted when its worst-group Cpk is between the minimum and minimum + this
Private Const TP_OUTLIER_PROBABILITY As Double = 0.005 ' chance a single part is an outlier
Private Const TP_OUTLIER_MIN As Double = 2.5       ' outlier kick, in noise sigmas
Private Const TP_OUTLIER_MAX As Double = 4#
' Linked holes (Swan 2026-12-13):
'   Holes FINISHED BY THE SAME TOOL in the same op (last tool of the hole in
'   ToolTable; the hole itself if it is not listed) form one group. A group
'   shares every TP source, the part-to-part noise, the outliers and the
'   tool-change days, and is sized on the tightest TP in it, so its holes stay
'   within about 2 um of each other (only TP_TOOL_OWN_NOISE differs).
'   Groups on the same face, or the same side of a face (hole chart), in the
'   same op share part of their sources only (TP_LINK_FACE, TP_LINK_SIDE):
'   related, but further apart. A looser hole in a tighter group is accepted
'   at any Cpk above the minimum.
Private Const TP_LINK_FACE As Double = 0.3         ' share of a group's sources common to its face (same op)
Private Const TP_LINK_SIDE As Double = 0.3         ' share common to its side of the face (same op)
Private Const TP_TOOL_OWN_NOISE As Double = 0.0003 ' mm, own noise of each hole in a tool group (capped at 2x)
Private Const TP_SOURCE_SCALE As Double = 0.85     ' typical source size = share x budget x this
Private Const LINK_MAX_MACHINES As Long = 6        ' machines covered by the shared source table
Private Const LINK_SLOTS As Long = 102             ' numbers stored per shared key (see LinkIndex)
Private Const NOISE_SLOTS As Long = 8              ' numbers stored per part for a tool group (see HoleNoiseIndex)
Private Const OUTPUT_DECIMALS As Long = 4          ' decimals stored in the results (the CMM reads 4 decimals)
Private Const MAX_REJECTION_TRIES As Long = 1000   ' tries per random value
Private Const MAX_ROW_TRIES As Long = 300          ' re-draws of a feature to reach the required Cpk

' ---------- Concentricity groups ----------
' Axis rows (X/Y/Z with their own tolerance) that have NO DRF row but sit next to a
' concentricity row (name contains CONC_WORD) are generated as a group, like a TP group:
' axis deviation limit = CONC_AXIS_FACTOR x concentricity upper limit, and
' concentricity = POSITION_MULTIPLIER x SQR(sum of squared axis deviations).
Private Const CONC_WORD As String = "CONC"
Private Const CONC_AXIS_FACTOR As Double = 0.35    ' axis limit = 35% of the concentricity upper limit
Private Const CONC_MIN_CPK As Double = 1#          ' minimum Cpk for these groups (instead of the user's minimum)
Private Const CONC_FIXTURE_SPLIT As Double = 0.3   ' extra level difference between fixtures (x drift amplitude)
Private Const CONC_SEARCH_ROWS As Long = 6         ' rows searched above and below a CONC row for its axes

' ---------- Linked concentricity pair (same CNC tool) ----------
' Two concentricity features cut by the same tool are generated together:
'   - their concentricity values differ by at most LINK_MAX_DIFF
'   - their Y/Z axes follow the same logic (same signs, nearly the same angle)
'   - each fixture has its OWN level history (no link between fixtures)
'   - the level climbs towards the upper limit, never above LINK_MAX_CONC, and
'     after reaching LINK_ADJUST_LEVEL a "reaction adjustment" drops it lower
'   - the Cpk is NOT enforced for this pair (the level is deliberately high)
' The features are found by a piece of their name (upper case).
Private Const LINK_KEY_A As String = "1H300_109MM_CONC_TO_W"
Private Const LINK_KEY_B As String = "DATUM_M_CONC_TO_W"
Private Const LINK_MAX_CONC As Double = 0.042      ' no part may exceed this concentricity
Private Const LINK_MIN_CONC As Double = 0.004
Private Const LINK_MAX_DIFF As Double = 0.0015     ' max difference between the two concentricities (targets, before rounding)
Private Const LINK_START_MIN As Double = 0.012     ' lowest level at the start of the run
Private Const LINK_START_MAX As Double = 0.03
Private Const LINK_PEAK_MIN As Double = 0.034      ' level the drift climbs towards
Private Const LINK_PEAK_MAX As Double = 0.039
Private Const LINK_ADJUST_LEVEL As Double = 0.034  ' from this level a regime ends with a reaction adjustment
Private Const LINK_RESET_MIN As Double = 0.012     ' level after the adjustment
Private Const LINK_RESET_MAX As Double = 0.028
Private Const LINK_MIN_REGIME_DAYS As Long = 14
Private Const LINK_MAX_REGIME_DAYS As Long = 35
Private Const LINK_STEADY_PROBABILITY As Double = 0.25   ' chance a regime stays level instead of climbing
Private Const LINK_NOISE As Double = 0.0025        ' part-to-part spread of the concentricity
Private Const LINK_ANGLE_DEG As Double = 45#       ' axes split the offset about this angle
Private Const LINK_ANGLE_RANGE_DEG As Double = 7#  ' angle stays within +/- this many degrees
Private Const PI_VALUE As Double = 3.14159265358979

' ---------- Temperature rows ----------
' Rows named TEMP_START ... and TEMP_END ... (last word X, Y, Z or M) are
' generated as a room temperature, not as a normal feature:
'   X, Y, Z = three sensors (each with a small fixed offset), M = their mean
'   TEMP_START = temperature when the part goes on the CMM,
'   TEMP_END   = a little higher (the part and room warm during the program)
' The temperature wanders slowly from day to day, is warmer in the afternoon
' and cooler at night, and is noisier on night shift. Values centre on the
' nominal given in your list (20) and stay inside its tolerance.
Private Const TEMP_START_NAME As String = "TEMP_START"
Private Const TEMP_END_NAME As String = "TEMP_END"
Private Const TEMP_MEAN_WORD As String = "M"
Private Const TEMP_DAILY_PERSISTENCE As Double = 0.85  ' how much of yesterday's offset carries over (0-1)
Private Const TEMP_DAILY_SD As Double = 0.12           ' day-to-day change (degrees)
Private Const TEMP_LEVEL_LIMIT As Double = 0.8         ' the daily offset never goes beyond +/- this
Private Const TEMP_DAY_CYCLE As Double = 0.25          ' afternoon-to-night swing amplitude (degrees)
Private Const TEMP_PEAK_HOUR As Double = 15#           ' warmest hour of the day
Private Const TEMP_NOISE_DAY As Double = 0.04          ' part-to-part noise, day shift
Private Const TEMP_NOISE_NIGHT As Double = 0.08        ' part-to-part noise, night shift
Private Const TEMP_RISE_MEAN As Double = 0.12          ' average rise from TEMP_START to TEMP_END
Private Const TEMP_RISE_SD As Double = 0.06
Private Const TEMP_SENSOR_SPREAD As Double = 0.3       ' sensors differ by up to +/- half of this (fixed offsets)
Private Const TEMP_SENSOR_NOISE As Double = 0.03       ' reading noise of each sensor

' ---------- Cast features (depend on the die) ----------
' Features whose name contains one of these pieces (upper case, comma separated)
' are cast features (transmission 6F100 CAST rows; the clutch has none): no machine, fixture or trend effects. Their average depends on
' the die number instead, so every die has its own level and the level changes
' when the die changes.
Private Const CAST_KEYWORDS As String = "6F100 CAST"
Private Const CAST_DIE_SHARE As Double = 0.7           ' share of the variation that is die-to-die (the rest is part-to-part)

' ---------- Finishing operation of each feature (from the tool lists) ----------
' A feature depends on the machine and fixture of the operation that FINISHES it,
' not always on the last operation. The hole/face ID in the feature name
' (e.g. 1H1011, 2F100, 6H600) is looked up in these lists. A name with several IDs
' follows the LATEST finishing operation of them. An ID that is not listed, or a
' name without an ID, is treated as finished in the last operation.
' Transmission: IDs finished in OP20 / finished in OP10 (everything else is OP30).
Private Const TMH_OP20_IDS As String = "22F100,22H101,2F1400,2F500,32F100,4H112,51F100,51F200,51H100,51H200,6F600,6F610,6F620,6F630,6F640,6H600"
Private Const TMH_OP10_IDS As String = "1F1010,1F1020,1F1030,1F1040,1H1011,1H1041,1H430,31H110,4H300,6F100,6F200,6F420,6H030"
' Clutch: IDs finished in OP10 (everything else is OP20).
Private Const CLH_OP10_IDS As String = "1F1400,1F210,1F220,1F230,1F600,1H011,34F100,35H101,36H101,37H101,4H101,52F100,52H110"
' Names without an ID (both products). MX, MY and MZ are the first-operation datums:
' a name containing one of these pieces is finished in the FIRST operation.
' DATUM C, W and X are the main last-operation datums: a name containing one of
' LAST_OP_NAME_PIECES is finished in the last operation, even if it also mentions MX/MY/MZ
' (e.g. DATUM_W_TP_TO_MZ|MX|MY).
Private Const FIRST_OP_NAME_PIECES As String = "MX_,MY_,MZ_,MZ1,MZ2,MZ3,-MX ,-MY ,-MZ "
Private Const LAST_OP_NAME_PIECES As String = "DATUM_C,DATUM_W,DATUM_X,DATUM C,DATUM W,DATUM X"

' ---------- Cpk settings ----------
' The minimum Cpk applies to EACH group of parts, not to the whole run:
'   hole positions, TP, concentricity and other features -> each machine+fixture
'   diameters -> each machine (both fixtures together)
'   cast features, temperatures -> all parts
' Groups with fewer than MIN_GROUP_PARTS parts are not judged; if no group has
' enough parts, the Cpk of all parts is used.
Private Const MIN_GROUP_PARTS As Long = 8
Private Const GROUP_ALL As Long = 0
Private Const GROUP_STATION As Long = 1
Private Const GROUP_MACHINE As Long = 2
Private Const CPK_SPREAD As Double = 1#            ' feature Cpk = requirement .. requirement + this

' ---------- Where each feature sits in its tolerance (non-TP features) ----------
' Each feature gets a spread capability Cp between the required Cpk and
' required + CP_SPREAD. The headroom between Cp and the required Cpk decides
' how far off centre the feature may sit: room = 1 - required / Cp (as a
' fraction of half the tolerance). A capable process is left off centre,
' one near the minimum has to be kept centred. The Cpk that results stays
' between the requirement and requirement + CPK_SPREAD.
' The direction and size of the offset come from a score that is partly
' SHARED: same-size diameters finished in the same op (same tool) share
' OFFSET_SHARE_TOOL of it, and OFFSET_SHARE_CP of their Cp; other machined
' features in the same op share OFFSET_SHARE_OP. Bores lean undersize and outside diameters oversize
' (the safe side) by SAFE_SIDE_BIAS. Cast and form features (nominal 0,
' lower tolerance 0) get their own score only.
Private Const CP_SPREAD As Double = 1.5            ' spread capability Cp = requirement .. requirement + this
Private Const OFFSET_SCORE_SCALE As Double = 1#    ' score / this = share of the room used (capped at 1)
Private Const OFFSET_SHARE_TOOL As Double = 0.85   ' diameters: share of the score common to same-size holes in one op
Private Const OFFSET_SHARE_CP As Double = 0.8      ' diameters: share of the Cp draw common to the same tool
Private Const OFFSET_SHARE_OP As Double = 0.4      ' other machined features: share common to the op
Private Const SAFE_SIDE_BIAS As Double = 0.8       ' score shift: bores undersize, outside diameters oversize
Private Const OD_NAME_PIECES As String = "OUTER,OD ,_OD,BOSS,SPIGOT,SHAFT" ' diameter names that mean an outside diameter
Private Const CONC_AXIS_SHIFT As Double = 0.4      ' concentricity axes: mean shift (fraction of the axis band), was the 40% prompt

' Tier table for tight tolerances: "band:Cpk" pairs, smallest band first.
' A feature whose tolerance band (upper limit - lower limit) is BELOW a band
' uses that Cpk instead of the minimum (never more than the minimum).
' Example: "0.015:1,0.03:1.33" means band < 0.015 -> Cpk 1.0,
'          band < 0.03 -> Cpk 1.33, anything wider -> your minimum.
' Use "" for no tiers. For TP rows the band is the TP tolerance.
Private Const TIER_TABLE As String = "0.015:1,0.03:1.33"

' ---------- Machine / fixture effects ----------
Private Const USE_MACHINE_FIXTURE_EFFECTS As Boolean = True
Private Const FIXTURE_DRIFT_SHARE As Double = 0.85 ' share of variation due to the station's own drift (drifting features)
Private Const FIXTURE_LEVEL_SHARE As Double = 0.6  ' share due to machine+fixture ("station") level for fixed-offset features
Private Const MACHINE_SHARE As Double = 0.2        ' share due to machine (diameters only)
Private Const DRIFT_FEATURE_PROBABILITY As Double = 0.5 ' chance a feature follows regimes (else one fixed offset per fixture)
Private Const MIN_REGIME_DAYS As Long = 7          ' a fixture stays in one "regime" (steady or drifting) for at least this many days
Private Const MAX_REGIME_DAYS As Long = 28         ' ... and at most this many days
Private Const DRIFT_REGIME_PROBABILITY As Double = 0.4  ' chance a regime drifts (otherwise it is steady around one value)
Private Const REGIME_RESET_PROBABILITY As Double = 0.5  ' chance the next regime restarts near the start level (otherwise it carries on from where it ended)
Private Const REGIME_RESET_SPREAD As Double = 1#  ' spread of a restarted station level (x amplitude); 1 = stations stay as far apart as at the start

' Diameters (tool wear): they only ever drift DOWN, towards the lower limit,
' and can stay steady for months.
Private Const DIAMETER_MIN_REGIME_DAYS As Long = 30
Private Const DIAMETER_MAX_REGIME_DAYS As Long = 120
Private Const DIAMETER_DRIFT_PROBABILITY As Double = 0.4  ' chance a diameter regime drifts down (otherwise steady)
Private Const DIAMETER_RESET_PROBABILITY As Double = 0.3  ' chance of a reset back up (tool change) after a regime

' ---------- Feature-name recognition ----------
Private Const POSITION_TOKEN As String = "DRF"     ' last word of a TP result row
Private Const DIAMETER_TOKENS As String = "D"      ' last word(s) of a diameter row, comma separated
Private Const AXIS_WORDS As String = "X,Y,Z"       ' last word(s) of a TP axis row, comma separated
Private Const MAX_TP_AXES As Long = 3              ' most axis rows in one TP group
Private Const MAX_GROUP_ROWS As Long = 4           ' most rows read above a DRF row

' Row roles found when the feature list is scanned
Private Const ROLE_NONE As Long = 0        ' normal feature (or blank name)
Private Const ROLE_AXIS As Long = 1        ' zero-tolerance axis row of a TP group
Private Const ROLE_TP_VALID As Long = 2    ' DRF row that has axis rows above it
Private Const ROLE_CONC_VALID As Long = 3  ' concentricity row that has axis rows next to it
Private Const ROLE_TEMP As Long = 4        ' TEMP_START / TEMP_END row (generated as a temperature)
Private Const ROLE_AXIS_ONLY As Long = 5   ' first row of a hole position measured as axes only (no DRF)
' Axis rows (X/Y/Z with a tolerance, no DRF or CONC row) are generated as hole
' positions with the TP model, unless their name contains one of these words
' (planes, depths and distances stay normal features). Cast rows stay cast.
Private Const AXIS_ONLY_SKIP_WORDS As String = "PLN,PLANE,DEPTH,DISTANCE,SHDR,LEDGE,TEMP_"
' Planes, distances and face positions (one row each) are generated the same
' way, along the face: names with one of PLANE_NAME_WORDS and none of
' DEPTH_NAME_WORDS, not a form row (nominal 0, lower limit 0), not a diameter,
' not cast. Their links: face / side from the F ID and the op.
Private Const PLANE_NAME_WORDS As String = "PLN,PLANE,DISTANCE,POSITION,POSITON,LOCATION,_TO_C, TO C"
Private Const DEPTH_NAME_WORDS As String = "DEPTH,SHDR,LEDGE,CHAMFER,TEMP_"

' ---------- Data structures ----------
Private Type PartRecord
    measurementDate As Long     ' date the part was measured (date serial)
    secondsOfDay As Long        ' time of measurement, seconds after midnight
    dmc As String               ' DMC = BENCHNUMBER
    dieNumber As Long
    machiningDate As Long       ' production day (date serial)
    lastOpMachine As Long       ' machine number of the last operation
    lastOpFixture As Long       ' fixture (1 or 2) of the last operation
    lastOpLabel As String       ' e.g. "30.4 F1" (OP30 for TMH, OP20 for CLH)
    upstreamLabel1 As String    ' TMH: OP20 label, CLH: OP10 label
    upstreamLabel2 As String    ' TMH: OP10 label, CLH: not used
End Type

Private Type FeatureSource
    sourceSheet As Worksheet
    nameCol As Long
    nominalCol As Long
    upperCol As Long
    lowerCol As Long
    firstRow As Long
    lastRow As Long
End Type

' ---------- Module state ----------
Private gTmhParts() As PartRecord
Private gClhParts() As PartRecord

Private hasSpareNormal As Boolean
Private spareNormal As Double

Private gUseStructure As Boolean           ' True when machine/fixture effects are used
Private gMachine() As Long                 ' last-op machine number of each part
Private gFixture() As Long                 ' last-op fixture number (1 or 2) of each part
Private gDayIndex() As Long                ' day number of each part (0 = first production day)
Private gStation() As Long                 ' machine + fixture combination of each part (1 .. gStationCount)
Private gStationCount As Long              ' number of machine / fixture combinations
Private gMachineOp() As Long               ' machine of each part for each operation (1 = last OP, 2 = first upstream OP, 3 = second upstream OP)
Private gFixtureOp() As Long               ' fixture of each part for each operation
Private gMachineCountOp(1 To 3) As Long    ' machines per operation
Private gRowOp() As String                 ' finishing operation of each feature row (for the check report)
Private gRowOpIndex() As Long              ' same, as operation index (1 = last op)
Private gDie() As Long                     ' die number of each part
Private gHourOfDay() As Double             ' measurement time of each part, hours after midnight
Private gCastMode As Boolean               ' True while a cast feature is generated
Private gTotalDays As Long                 ' number of production days
Private gMachineCount As Long

Private gBelowMinCpk As Long               ' features that could not reach their Cpk
Private gLoweredCpk As Long                ' features whose Cpk was lowered by the tier table
Private gGeneratedFeatureCount As Long
Private gGeneratedDiameterCount As Long
Private gGeneratedPositionCount As Long
Private gGeneratedConcCount As Long
Private gLinkedPairCount As Long
Private gRowType() As String               ' kind of each feature row, used by the check report
Private gFixtureSplit As Double            ' extra fixture separation used while generating a concentricity group
Private gShareKeys() As String             ' keys of the shared offset scores (tool or op) of the current product
Private gShareScores() As Double           ' shared offset score for each key
Private gShareCount As Long                ' number of shared scores in use
Private gLinkKeys() As String              ' keys of the shared TP sources (hole, tool, face)
Private gLinkData() As Double              ' (1 To LINK_SLOTS, 1 To key count) shared random numbers
Private gLinkCount As Long
Private gHoleNoiseKeys() As String         ' holes whose part-to-part noise is shared
Private gHoleNoise() As Double             ' (1 To parts x 3, 1 To hole count)
Private gHoleNoiseCount As Long
Private gGroupNoiseSigma() As Double       ' noise sigma chosen by the first hole of each tool group
Private gGroupSystematicScale() As Double  ' systematic scale chosen by the first hole of each tool group
Private gRowNames() As String              ' cleaned feature names of the current product
Private gTpHoleKey() As String             ' per DRF row: op + finishing tool (or hole ID / datum letter)
Private gTpFaceKey() As String             ' per DRF row: op + face ("" if unknown)
Private gTpSideKey() As String             ' per DRF row: op + side of the face, e.g. 1.13 ("" if unknown)
Private gTpToolKeys() As String            ' per DRF row: tools of that op, comma separated
Private gTpHoleTol() As Double             ' per DRF row: tightest TP tolerance of its hole
Private gIsTransmission As Boolean         ' product being generated
Private gDiaKeys() As String               ' finishing tools of the diameters generated so far
Private gDiaFraction() As Double           ' (1 To parts, 1 To tool count): value as a fraction of the band
Private gDiaCount As Long
Private gSkippedFeatureCount As Long
Private gInvalidPositionCount As Long
Private gLonelyPositionCount As Long

'===============================================================
' MAIN MACRO
'===============================================================

Public Sub GenerateCMMDataset()

    Dim productChoice As Long
    Dim doTransmission As Boolean
    Dim doClutch As Boolean

    Dim startDate As Date
    Dim endDate As Date

    Dim tmhSource As FeatureSource
    Dim clhSource As FeatureSource
    Dim outputWorkbook As Workbook

    Dim minimumCpk As Double
    Dim featureShift As Double

    Dim existingSheets As String
    Dim summaryText As String
    Dim firstSheetName As String

    Dim rawNames As Variant
    Dim nominals As Variant
    Dim uppers As Variant
    Dim lowers As Variant
    Dim results() As Variant

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldStatusBar As Variant

    Dim settingsStored As Boolean
    Dim generationCompleted As Boolean
    Dim startTime As Double

    Dim savedErrorNumber As Long
    Dim savedErrorDescription As String

    On Error GoTo ErrorHandler

    '-----------------------------------------------------------
    ' Questions
    '-----------------------------------------------------------

    productChoice = AskProduct()

    If productChoice = 0 Then Exit Sub

    doTransmission = (productChoice = 1 Or productChoice = 3)
    doClutch = (productChoice = 2 Or productChoice = 3)

    If Not AskDate("Start date (dd/mm/yyyy):", startDate) Then Exit Sub
    If Not AskDate("End date (dd/mm/yyyy):", endDate) Then Exit Sub

    If endDate < startDate Then
        MsgBox "End date is before start date.", vbExclamation
        Exit Sub
    End If

    If doTransmission Then

        If Not SelectFeatureSource("Transmission (TMH)", tmhSource) Then Exit Sub

        Set outputWorkbook = tmhSource.sourceSheet.Parent

    End If

    If doClutch Then

        If Not SelectFeatureSource("Clutch (CLH)", clhSource) Then Exit Sub

        If outputWorkbook Is Nothing Then
            Set outputWorkbook = clhSource.sourceSheet.Parent
        End If

    End If

    If doTransmission Then

        If IsOutputSheetName(tmhSource.sourceSheet.Name) Then

            MsgBox "The transmission feature list is on the sheet '" & _
                   tmhSource.sourceSheet.Name & "', which this macro " & _
                   "uses for output. Rename that sheet first.", _
                   vbExclamation, "Sheet name clash"

            Exit Sub

        End If

    End If

    If doClutch Then

        If IsOutputSheetName(clhSource.sourceSheet.Name) Then

            MsgBox "The clutch feature list is on the sheet '" & _
                   clhSource.sourceSheet.Name & "', which this macro " & _
                   "uses for output. Rename that sheet first.", _
                   vbExclamation, "Sheet name clash"

            Exit Sub

        End If

    End If

    minimumCpk = GetPositiveNumber( _
        "Enter the MINIMUM Cpk." & vbCrLf & vbCrLf & _
        "Each feature gets its own Cpk between this value and " & _
        "this value + " & Format(CPK_SPREAD, "0.0#") & "." & vbCrLf & _
        "Tight tolerances are lowered by TIER_TABLE.", _
        "Minimum Cpk", _
        1.67)

    If minimumCpk = 0 Then Exit Sub

    'Feature means now follow from each feature's Cpk and shared tool/op
    'offsets (see CP_SPREAD). Only concentricity axes still use a fixed shift.
    featureShift = CONC_AXIS_SHIFT

    '-----------------------------------------------------------
    ' Warn before replacing existing output sheets
    '-----------------------------------------------------------

    existingSheets = vbNullString

    If doTransmission Then

        If SheetHasData(outputWorkbook, TMH_OUTPUT_SHEET) Then
            existingSheets = existingSheets & vbCrLf & TMH_OUTPUT_SHEET
        End If

        If SheetHasData(outputWorkbook, TMH_CHECK_SHEET) Then
            existingSheets = existingSheets & vbCrLf & TMH_CHECK_SHEET
        End If

    End If

    If doClutch Then

        If SheetHasData(outputWorkbook, CLH_OUTPUT_SHEET) Then
            existingSheets = existingSheets & vbCrLf & CLH_OUTPUT_SHEET
        End If

        If SheetHasData(outputWorkbook, CLH_CHECK_SHEET) Then
            existingSheets = existingSheets & vbCrLf & CLH_CHECK_SHEET
        End If

    End If

    If Len(existingSheets) > 0 Then

        If MsgBox( _
            "These sheets already contain data and will be replaced:" & _
            vbCrLf & existingSheets & vbCrLf & vbCrLf & "Continue?", _
            vbQuestion + vbYesNo + vbDefaultButton2, _
            "Replace sheets?") <> vbYes Then

            Exit Sub

        End If

    End If

    '-----------------------------------------------------------
    ' Store Excel settings
    '-----------------------------------------------------------

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldStatusBar = Application.StatusBar

    settingsStored = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Building the measurement schedule..."

    startTime = Timer
    Randomize
    hasSpareNormal = False

    '-----------------------------------------------------------
    ' Schedule for both products (one consistent timeline)
    '-----------------------------------------------------------

    BuildSchedule startDate, endDate

    '-----------------------------------------------------------
    ' Feature data + final sheet for each chosen product
    '-----------------------------------------------------------

    If doTransmission Then

        Application.StatusBar = "Generating transmission feature data..."

        GenerateProductData tmhSource, True, gTmhParts, minimumCpk, featureShift, _
                            rawNames, nominals, uppers, lowers, results

        WriteFinalSheet outputWorkbook, TMH_OUTPUT_SHEET, True, gTmhParts, _
                        rawNames, nominals, uppers, lowers, results

        WriteCheckReport outputWorkbook, TMH_CHECK_SHEET, gTmhParts, _
                         rawNames, nominals, uppers, lowers, results, minimumCpk

        summaryText = summaryText & ProductSummary( _
            "Transmission", TMH_OUTPUT_SHEET & "' and '" & TMH_CHECK_SHEET, UBound(gTmhParts))

        firstSheetName = TMH_OUTPUT_SHEET

    End If

    If doClutch Then

        Application.StatusBar = "Generating clutch feature data..."

        GenerateProductData clhSource, False, gClhParts, minimumCpk, featureShift, _
                            rawNames, nominals, uppers, lowers, results

        WriteFinalSheet outputWorkbook, CLH_OUTPUT_SHEET, False, gClhParts, _
                        rawNames, nominals, uppers, lowers, results

        WriteCheckReport outputWorkbook, CLH_CHECK_SHEET, gClhParts, _
                         rawNames, nominals, uppers, lowers, results, minimumCpk

        summaryText = summaryText & ProductSummary( _
            "Clutch", CLH_OUTPUT_SHEET & "' and '" & CLH_CHECK_SHEET, UBound(gClhParts))

        If Len(firstSheetName) = 0 Then firstSheetName = CLH_OUTPUT_SHEET

    End If

    generationCompleted = True

CleanExit:

    If settingsStored Then

        Application.Calculation = oldCalculation
        Application.EnableEvents = oldEnableEvents
        Application.ScreenUpdating = oldScreenUpdating
        Application.StatusBar = oldStatusBar

    End If

    If generationCompleted Then

        outputWorkbook.Worksheets(firstSheetName).Activate

        MsgBox "CMM data generation is complete." & vbCrLf & vbCrLf & _
               summaryText & _
               "Minimum Cpk: " & minimumCpk & vbCrLf & _
               "Time taken: " & Format(Timer - startTime, "0.0") & " s", _
               vbInformation, "Generation complete"

    End If

    Exit Sub

ErrorHandler:

    savedErrorNumber = Err.Number
    savedErrorDescription = Err.Description

    On Error Resume Next

    If settingsStored Then

        Application.Calculation = oldCalculation
        Application.EnableEvents = oldEnableEvents
        Application.ScreenUpdating = oldScreenUpdating
        Application.StatusBar = oldStatusBar

    End If

    On Error GoTo 0

    MsgBox "The macro stopped because of an error." & _
           vbCrLf & vbCrLf & _
           "Error " & savedErrorNumber & ": " & _
           savedErrorDescription, _
           vbExclamation, "CMM data generator"

End Sub

'===============================================================
' QUESTIONS
'===============================================================

' 1 = Transmission, 2 = Clutch, 3 = Both, 0 = cancelled / invalid
Private Function AskProduct() As Long

    Dim answer As String

    AskProduct = 0

    answer = InputBox( _
        "Which product?" & vbCrLf & vbCrLf & _
        "1 = Transmission (TMH)" & vbCrLf & _
        "2 = Clutch (CLH)" & vbCrLf & _
        "3 = Both", _
        "Product", "3")

    If Len(Trim$(answer)) = 0 Then Exit Function

    If Not IsNumeric(answer) Then
        MsgBox "Enter 1, 2 or 3.", vbExclamation, "Product"
        Exit Function
    End If

    If CLng(answer) < 1 Or CLng(answer) > 3 Then
        MsgBox "Enter 1, 2 or 3.", vbExclamation, "Product"
        Exit Function
    End If

    AskProduct = CLng(answer)

End Function

' Asks for the feature names (one column, names only, no header) and
' for any cell in the nominal, upper tolerance and lower tolerance columns.
Private Function SelectFeatureSource( _
    ByVal productName As String, _
    ByRef src As FeatureSource) As Boolean

    Dim namesRange As Range
    Dim nominalCell As Range
    Dim upperCell As Range
    Dim lowerCell As Range

    SelectFeatureSource = False

    Set namesRange = SelectRangeDialog( _
        "Select the FEATURE NAMES for " & productName & "." & vbCrLf & vbCrLf & _
        "Select the names only (no header row). The rows selected " & _
        "are the features that will be generated.", _
        "Feature names - " & productName)

    If namesRange Is Nothing Then Exit Function

    If namesRange.Areas.Count > 1 Or namesRange.Columns.Count > 1 Then

        MsgBox "Select one column of feature names.", _
               vbExclamation, "Invalid selection"

        Exit Function

    End If

    Set nominalCell = SelectColumnCell( _
        "Select any cell in the NOMINAL column for " & productName & ".", _
        "Nominal column - " & productName)

    If nominalCell Is Nothing Then Exit Function

    Set upperCell = SelectColumnCell( _
        "Select any cell in the UPPER TOLERANCE column for " & _
        productName & "." & vbCrLf & _
        "The values must be deviations from nominal.", _
        "Upper tolerance column - " & productName)

    If upperCell Is Nothing Then Exit Function

    Set lowerCell = SelectColumnCell( _
        "Select any cell in the LOWER TOLERANCE column for " & _
        productName & "." & vbCrLf & _
        "The values must be deviations from nominal.", _
        "Lower tolerance column - " & productName)

    If lowerCell Is Nothing Then Exit Function

    If Not nominalCell.Worksheet Is namesRange.Worksheet _
       Or Not upperCell.Worksheet Is namesRange.Worksheet _
       Or Not lowerCell.Worksheet Is namesRange.Worksheet Then

        MsgBox "All feature list columns must be on the same worksheet.", _
               vbExclamation, "Invalid selection"

        Exit Function

    End If

    Set src.sourceSheet = namesRange.Worksheet
    src.nameCol = namesRange.Column
    src.nominalCol = nominalCell.Column
    src.upperCol = upperCell.Column
    src.lowerCol = lowerCell.Column
    src.firstRow = namesRange.Row
    src.lastRow = namesRange.Row + namesRange.Rows.Count - 1

    SelectFeatureSource = True

End Function

'===============================================================
' SCHEDULE
'===============================================================

' Builds the parts of BOTH products day by day, so the clutch times
' always follow the transmission times of the same day.
Private Sub BuildSchedule( _
    ByVal startDate As Date, _
    ByVal endDate As Date)

    Dim dayCount As Long
    Dim dayIndex As Long
    Dim dl As Long
    Dim fixture As Long
    Dim secs As Long
    Dim nextFreeSecs As Long
    Dim m As Long
    Dim tmhIndex As Long
    Dim clhIndex As Long

    Dim order() As Long
    Dim tmhOp20() As String
    Dim tmhOp10() As String
    Dim clhOp10() As String
    Dim tmhDie As String
    Dim clhDie As String
    Dim partDie As String
    Dim usedDMC As New Collection

    dayCount = CLng(endDate) - CLng(startDate) + 1

    ReDim gTmhParts(1 To dayCount * TMH_OP30_MACHINES)
    ReDim gClhParts(1 To dayCount * CLH_OP20_MACHINES)

    dayIndex = 0

    For dl = CLng(startDate) To CLng(endDate)

        fixture = ((FIRST_FIXTURE - 1 + dayIndex) Mod 2) + 1

        ' Seconds after midnight of the production day (can exceed 86400)
        secs = MinutesOf(START_TIME) * 60 + _
               RandBetween(-START_JITTER_MIN * 60, START_JITTER_MIN * 60)

        ' Never start before the previous day's last part (plus changeover) is done
        If secs < nextFreeSecs Then secs = nextFreeSecs

        ' One die per product per day (usually)
        tmhDie = PickDie(TMH_DIES, vbNullString)
        clhDie = PickDie(CLH_DIES, vbNullString)

        ' ---- Transmissions ----
        order = ShuffledNumbers(TMH_OP30_MACHINES)
        tmhOp20 = UpstreamLabels("20", TMH_OP20_MACHINES, TMH_OP30_MACHINES)
        tmhOp10 = UpstreamLabels("10", TMH_OP10_MACHINES, TMH_OP30_MACHINES)

        For m = 1 To TMH_OP30_MACHINES

            tmhIndex = tmhIndex + 1
            partDie = SampleDie(TMH_DIES, tmhDie)

            With gTmhParts(tmhIndex)
                .measurementDate = dl + secs \ 86400
                .secondsOfDay = secs Mod 86400
                .dmc = MakeDMC(TMH_PREFIX, partDie, .measurementDate, usedDMC)
                .dieNumber = CLng(partDie)
                .machiningDate = dl
                .lastOpMachine = order(m)
                .lastOpFixture = fixture
                .lastOpLabel = "30." & order(m) & " F" & fixture
                .upstreamLabel1 = tmhOp20(m)
                .upstreamLabel2 = tmhOp10(m)
            End With

            AdvanceTime secs

        Next m

        ' ---- Clutches ----
        order = ShuffledNumbers(CLH_OP20_MACHINES)
        clhOp10 = UpstreamLabels("10", CLH_OP10_MACHINES, CLH_OP20_MACHINES)

        For m = 1 To CLH_OP20_MACHINES

            clhIndex = clhIndex + 1
            partDie = SampleDie(CLH_DIES, clhDie)

            With gClhParts(clhIndex)
                .measurementDate = dl + secs \ 86400
                .secondsOfDay = secs Mod 86400
                .dmc = MakeDMC(CLH_PREFIX, partDie, .measurementDate, usedDMC)
                .dieNumber = CLng(partDie)
                .machiningDate = dl
                .lastOpMachine = order(m)
                .lastOpFixture = fixture
                .lastOpLabel = "20." & order(m) & " F" & fixture
                .upstreamLabel1 = clhOp10(m)
                .upstreamLabel2 = vbNullString
            End With

            AdvanceTime secs

        Next m

        nextFreeSecs = secs - 86400     ' CMM free again, relative to next day's midnight
        dayIndex = dayIndex + 1

    Next dl

End Sub

'===============================================================
' FEATURE DATA FOR ONE PRODUCT
'===============================================================

Private Sub GenerateProductData( _
    ByRef src As FeatureSource, _
    ByVal isTransmission As Boolean, _
    ByRef parts() As PartRecord, _
    ByVal minimumCpk As Double, _
    ByVal featureShift As Double, _
    ByRef rawNames As Variant, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant)

    Dim numberOfRows As Long
    Dim numberOfParts As Long

    Dim i As Long
    Dim j As Long
    Dim k As Long

    Dim featureNames() As String
    Dim lastWords() As String
    Dim opRow() As Long
    Dim axisStem As String
    Dim axisUsedWords As String
    Dim roles() As Long
    Dim groupAxes() As Long
    Dim groupAxisCount() As Long
    Dim axisRows() As Long
    Dim axisUsed(1 To MAX_TP_AXES) As String
    Dim geometryToken As String
    Dim upperName As String
    Dim concNominal As Double
    Dim concLower As Double
    Dim concUpper As Double
    Dim distance As Long
    Dim side As Long
    Dim candidate As Long
    Dim alreadyUsed As Boolean
    Dim u As Long

    Dim linkedRowA As Long
    Dim linkedRowB As Long
    Dim linkedDone As Boolean
    Dim axisRowsB() As Long

    Dim stemName As String
    Dim sameNameCount As Long
    Dim axisCount As Long
    Dim isDiameter As Boolean

    numberOfRows = src.lastRow - src.firstRow + 1
    numberOfParts = UBound(parts)

    gBelowMinCpk = 0
    gLoweredCpk = 0
    gGeneratedFeatureCount = 0
    gGeneratedDiameterCount = 0
    gGeneratedPositionCount = 0
    gGeneratedConcCount = 0
    gLinkedPairCount = 0
    gSkippedFeatureCount = 0
    gInvalidPositionCount = 0
    gLonelyPositionCount = 0

    SetStructureFromParts parts, isTransmission

    '-----------------------------------------------------------
    ' Read the source columns ONCE
    '-----------------------------------------------------------

    rawNames = ReadColumn(src.sourceSheet, src.nameCol, src.firstRow, numberOfRows)
    nominals = ReadColumn(src.sourceSheet, src.nominalCol, src.firstRow, numberOfRows)
    uppers = ReadColumn(src.sourceSheet, src.upperCol, src.firstRow, numberOfRows)
    lowers = ReadColumn(src.sourceSheet, src.lowerCol, src.firstRow, numberOfRows)

    ReDim featureNames(1 To numberOfRows)
    ReDim lastWords(1 To numberOfRows)
    ReDim roles(1 To numberOfRows)
    ReDim groupAxes(1 To numberOfRows, 1 To MAX_TP_AXES)
    ReDim groupAxisCount(1 To numberOfRows)
    ReDim gRowType(1 To numberOfRows)
    ReDim gRowOp(1 To numberOfRows)
    ReDim gRowOpIndex(1 To numberOfRows)
    ReDim opRow(1 To numberOfRows)
    ReDim results(1 To numberOfRows, 1 To numberOfParts)

    gIsTransmission = isTransmission

    'Shared offset scores and TP links start afresh for each product.
    gShareCount = 0
    ReDim gShareKeys(1 To 1)
    ReDim gShareScores(1 To 1)
    gLinkCount = 0
    ReDim gLinkKeys(1 To 1)
    ReDim gLinkData(1 To LINK_SLOTS, 1 To 1)
    gHoleNoiseCount = 0
    ReDim gHoleNoiseKeys(1 To 1)
    ReDim gHoleNoise(1 To NOISE_SLOTS * numberOfParts, 1 To 1)
    ReDim gGroupNoiseSigma(1 To 1)
    ReDim gGroupSystematicScale(1 To 1)
    ReDim gRowNames(1 To numberOfRows)
    gDiaCount = 0
    ReDim gDiaKeys(1 To 1)
    ReDim gDiaFraction(1 To numberOfParts, 1 To 1)

    For i = 1 To numberOfRows
        featureNames(i) = CleanName(rawNames(i))
        lastWords(i) = LastWord(featureNames(i))
        opRow(i) = FinishingOpIndex(featureNames(i), isTransmission)
        gRowOpIndex(i) = opRow(i)
        gRowNames(i) = featureNames(i)
    Next i

    '-----------------------------------------------------------
    ' Scan the feature list: find the TP groups
    '
    ' For each row whose last word is DRF, look at the rows directly
    ' above it that carry the same name (apart from the last word).
    ' Those ending in X, Y or Z with zero tolerance are the axis rows.
    '-----------------------------------------------------------

    For i = 1 To numberOfRows

        If lastWords(i) = POSITION_TOKEN Then

            stemName = StemOf(featureNames(i))
            sameNameCount = 0
            j = i - 1

            Do While j >= 1 And sameNameCount < MAX_GROUP_ROWS

                If roles(j) <> ROLE_NONE Then Exit Do
                If lastWords(j) = POSITION_TOKEN Then Exit Do
                If StemOf(featureNames(j)) <> stemName Then Exit Do

                sameNameCount = sameNameCount + 1
                j = j - 1

            Loop

            axisCount = 0

            For k = j + 1 To i - 1

                If IsAxisWord(lastWords(k)) _
                   And axisCount < MAX_TP_AXES Then

                    If IsZeroWidthTolerance( _
                            nominals(k), uppers(k), lowers(k)) Then

                        axisCount = axisCount + 1
                        groupAxes(i, axisCount) = k

                    End If

                End If

            Next k

            If axisCount > 0 Then

                roles(i) = ROLE_TP_VALID
                groupAxisCount(i) = axisCount

                For k = 1 To axisCount
                    roles(groupAxes(i, k)) = ROLE_AXIS
                Next k

            End If

        End If

    Next i

    '-----------------------------------------------------------
    ' Concentricity groups: a row containing CONC_WORD whose axis rows
    ' (X/Y/Z, own tolerance, no DRF row) sit within CONC_SEARCH_ROWS rows.
    ' The axis rows must carry the geometry name (second-to-last word of
    ' the axis name) inside the concentricity row's name.
    '-----------------------------------------------------------

    For i = 1 To numberOfRows

        If roles(i) = ROLE_NONE And Len(featureNames(i)) > 0 _
           And lastWords(i) <> POSITION_TOKEN _
           And Not IsDiameterWord(lastWords(i)) _
           And Not IsAxisWord(lastWords(i)) Then

            upperName = UCase$(featureNames(i))

            If InStr(1, upperName, CONC_WORD, vbBinaryCompare) > 0 Then

                If TryGetFeatureLimits(nominals(i), uppers(i), lowers(i), _
                                       concNominal, concLower, concUpper) Then

                    If concUpper > concNominal Then

                        axisCount = 0

                        'Nearest rows first: distance 1, 2, ... above and below.
                        For distance = 1 To CONC_SEARCH_ROWS

                            For side = 1 To 2

                                If side = 1 Then
                                    candidate = i - distance
                                Else
                                    candidate = i + distance
                                End If

                                If candidate >= 1 And candidate <= numberOfRows _
                                   And axisCount < MAX_TP_AXES Then

                                    If roles(candidate) = ROLE_NONE _
                                       And IsAxisWord(lastWords(candidate)) Then

                                        geometryToken = SecondLastWord(featureNames(candidate))

                                        If Len(geometryToken) > 0 Then

                                            If InStr(1, upperName, geometryToken, vbBinaryCompare) > 0 _
                                               And Not IsZeroWidthTolerance( _
                                                   nominals(candidate), uppers(candidate), _
                                                   lowers(candidate)) Then

                                                'One row per axis word (X, Y or Z).
                                                alreadyUsed = False

                                                For u = 1 To axisCount
                                                    If axisUsed(u) = lastWords(candidate) Then
                                                        alreadyUsed = True
                                                    End If
                                                Next u

                                                If Not alreadyUsed Then
                                                    axisCount = axisCount + 1
                                                    axisUsed(axisCount) = lastWords(candidate)
                                                    groupAxes(i, axisCount) = candidate
                                                End If

                                            End If

                                        End If

                                    End If

                                End If

                            Next side

                        Next distance

                        If axisCount > 0 Then

                            roles(i) = ROLE_CONC_VALID
                            groupAxisCount(i) = axisCount

                            For k = 1 To axisCount
                                roles(groupAxes(i, k)) = ROLE_AXIS
                            Next k

                        End If

                    End If

                End If

            End If

        End If

    Next i

    'Hole positions measured as axes only (no DRF / CONC row): rows with the
    'same name apart from the axis word form one group.
    For i = 1 To numberOfRows

        If roles(i) = ROLE_NONE And Len(featureNames(i)) > 0 Then

            If IsAxisWord(lastWords(i)) _
               And Not IsZeroWidthTolerance(nominals(i), uppers(i), lowers(i)) _
               And Not IsCastFeature(featureNames(i)) _
               And Not NameHasPiece(UCase$(featureNames(i)), AXIS_ONLY_SKIP_WORDS) Then

                axisStem = Left$(featureNames(i), Len(featureNames(i)) - Len(lastWords(i)))
                axisUsedWords = "," & UCase$(lastWords(i)) & ","
                groupAxisCount(i) = 1
                groupAxes(i, 1) = i

                For j = i + 1 To numberOfRows
                    If j > i + MAX_GROUP_ROWS Then Exit For
                    If groupAxisCount(i) >= MAX_TP_AXES Then Exit For
                    If roles(j) = ROLE_NONE And IsAxisWord(lastWords(j)) Then
                        If Left$(featureNames(j), Len(featureNames(j)) - Len(lastWords(j))) = axisStem _
                           And InStr(1, axisUsedWords, "," & UCase$(lastWords(j)) & ",") = 0 _
                           And Not IsZeroWidthTolerance(nominals(j), uppers(j), lowers(j)) Then
                            groupAxisCount(i) = groupAxisCount(i) + 1
                            groupAxes(i, groupAxisCount(i)) = j
                            axisUsedWords = axisUsedWords & UCase$(lastWords(j)) & ","
                            roles(j) = ROLE_AXIS
                        End If
                    End If
                Next j

                roles(i) = ROLE_AXIS_ONLY

            End If

        End If

    Next i

    'Planes, distances and face positions: one row each, same model.
    For i = 1 To numberOfRows

        If roles(i) = ROLE_NONE And Len(featureNames(i)) > 0 Then

            If IsPlaneRow(featureNames(i), lastWords(i), nominals(i), uppers(i), lowers(i)) Then
                groupAxisCount(i) = 1
                groupAxes(i, 1) = i
                roles(i) = ROLE_AXIS_ONLY
            End If

        End If

    Next i

    'Temperature rows are generated separately.
    GenerateTemperatureRows parts, featureNames, lastWords, roles, _
                            nominals, uppers, lowers, results, numberOfParts

    'Find the linked concentricity pair (both must have two axis rows).
    For i = 1 To numberOfRows

        If roles(i) = ROLE_CONC_VALID Then

            If groupAxisCount(i) = 2 Then

                upperName = UCase$(featureNames(i))

                If linkedRowA = 0 And InStr(1, upperName, LINK_KEY_A, vbBinaryCompare) > 0 Then
                    linkedRowA = i
                ElseIf linkedRowB = 0 And InStr(1, upperName, LINK_KEY_B, vbBinaryCompare) > 0 Then
                    linkedRowB = i
                End If

            End If

        End If

    Next i

    'Hole, tool and face of every TP group (links related holes).
    PrepareTpLinks featureNames, roles, opRow, nominals, uppers, lowers, _
                   numberOfRows, isTransmission

    '-----------------------------------------------------------
    ' Generate every row in memory
    '-----------------------------------------------------------

    For i = 1 To numberOfRows

        If Len(featureNames(i)) > 0 Then

            Select Case roles(i)

                Case ROLE_NONE

                    If lastWords(i) = POSITION_TOKEN Then
                        gLonelyPositionCount = gLonelyPositionCount + 1
                    End If

                    isDiameter = IsDiameterWord(lastWords(i))

                    UseOperation opRow(i)
                    gCastMode = (Not isDiameter) And IsCastFeature(featureNames(i))

                    If GenerateStandardFeature( _
                            i, isDiameter, featureNames(i), opRow(i), _
                            nominals, uppers, lowers, _
                            results, numberOfParts, _
                            minimumCpk) Then

                        gGeneratedFeatureCount = gGeneratedFeatureCount + 1

                        If isDiameter Then
                            gGeneratedDiameterCount = gGeneratedDiameterCount + 1
                        End If

                    Else

                        gSkippedFeatureCount = gSkippedFeatureCount + 1

                    End If

                    gCastMode = False

                Case ROLE_TP_VALID

                    UseOperation opRow(i)

                    ReDim axisRows(1 To groupAxisCount(i))

                    For k = 1 To groupAxisCount(i)
                        axisRows(k) = groupAxes(i, k)
                    Next k

                    If GeneratePositionGroup( _
                            axisRows, groupAxisCount(i), i, _
                            nominals, uppers, lowers, _
                            results, numberOfParts, _
                            minimumCpk, featureShift, False) Then

                        gGeneratedPositionCount = gGeneratedPositionCount + 1

                    Else

                        gInvalidPositionCount = gInvalidPositionCount + 1

                        For k = 1 To groupAxisCount(i)
                            MarkRowAsError results, axisRows(k), numberOfParts
                        Next k

                        MarkRowAsError results, i, numberOfParts

                    End If

                Case ROLE_CONC_VALID

                    If linkedRowA > 0 And linkedRowB > 0 _
                       And (i = linkedRowA Or i = linkedRowB) Then

                        If Not linkedDone Then

                            linkedDone = True

                            UseOperation opRow(linkedRowA)

                            ReDim axisRows(1 To 2)
                            ReDim axisRowsB(1 To 2)

                            For k = 1 To 2
                                axisRows(k) = groupAxes(linkedRowA, k)
                                axisRowsB(k) = groupAxes(linkedRowB, k)
                            Next k

                            If GenerateLinkedConcentricity( _
                                    axisRows, linkedRowA, axisRowsB, linkedRowB, _
                                    nominals, uppers, lowers, results, numberOfParts) Then

                                gGeneratedConcCount = gGeneratedConcCount + 2
                                gLinkedPairCount = gLinkedPairCount + 1

                            Else

                                gInvalidPositionCount = gInvalidPositionCount + 2

                                For k = 1 To 2
                                    MarkRowAsError results, axisRows(k), numberOfParts
                                    MarkRowAsError results, axisRowsB(k), numberOfParts
                                Next k

                                MarkRowAsError results, linkedRowA, numberOfParts
                                MarkRowAsError results, linkedRowB, numberOfParts

                            End If

                        End If

                    Else

                        UseOperation opRow(i)

                        ReDim axisRows(1 To groupAxisCount(i))

                        For k = 1 To groupAxisCount(i)
                            axisRows(k) = groupAxes(i, k)
                        Next k

                        If GeneratePositionGroup( _
                                axisRows, groupAxisCount(i), i, _
                                nominals, uppers, lowers, _
                                results, numberOfParts, _
                                minimumCpk, featureShift, True) Then

                            gGeneratedConcCount = gGeneratedConcCount + 1

                        Else

                            gInvalidPositionCount = gInvalidPositionCount + 1

                            For k = 1 To groupAxisCount(i)
                                MarkRowAsError results, axisRows(k), numberOfParts
                            Next k

                            MarkRowAsError results, i, numberOfParts

                        End If

                    End If

                Case ROLE_AXIS_ONLY

                    UseOperation opRow(i)

                    ReDim axisRows(1 To groupAxisCount(i))

                    For k = 1 To groupAxisCount(i)
                        axisRows(k) = groupAxes(i, k)
                    Next k

                    If GenerateAxisOnlyGroup( _
                            axisRows, groupAxisCount(i), nominals, uppers, lowers, _
                            results, numberOfParts, minimumCpk, opRow(i)) Then

                        gGeneratedFeatureCount = gGeneratedFeatureCount + groupAxisCount(i)

                    Else

                        gSkippedFeatureCount = gSkippedFeatureCount + groupAxisCount(i)

                        For k = 1 To groupAxisCount(i)
                            MarkRowAsError results, axisRows(k), numberOfParts
                        Next k

                    End If

                Case Else

                    'ROLE_AXIS rows are written together with their DRF / CONC / position row.

            End Select

        End If

    Next i

    UseOperation 1

    '-----------------------------------------------------------
    ' Kind of every row (used by the check report)
    '-----------------------------------------------------------

    For i = 1 To numberOfRows

        If Len(featureNames(i)) = 0 Then
            gRowType(i) = vbNullString
        ElseIf IsDiameterWord(lastWords(i)) Then
            gRowType(i) = "Diameter"
        Else
            gRowType(i) = "Feature"
        End If

        If roles(i) = ROLE_NONE And gRowType(i) = "Feature" Then
            If IsCastFeature(featureNames(i)) Then gRowType(i) = "Cast (die)"
        End If

        If roles(i) = ROLE_TEMP Then gRowType(i) = "Temperature"

        If Len(gRowType(i)) > 0 Then
            If gRowType(i) = "Temperature" Then
                gRowOp(i) = "-"
            ElseIf gRowType(i) = "Cast (die)" Then
                gRowOp(i) = "Cast"
            Else
                gRowOp(i) = OperationText(opRow(i), isTransmission)
            End If
        End If

    Next i

    For i = 1 To numberOfRows

        If roles(i) = ROLE_TP_VALID Then

            gRowType(i) = "TP (DRF)"

            For k = 1 To groupAxisCount(i)
                gRowType(groupAxes(i, k)) = "TP axis"
            Next k

        ElseIf roles(i) = ROLE_AXIS_ONLY Then

            For k = 1 To groupAxisCount(i)
                If IsAxisWord(lastWords(groupAxes(i, k))) And _
                   Not NameHasPiece(UCase$(featureNames(i)), AXIS_ONLY_SKIP_WORDS) Then
                    gRowType(groupAxes(i, k)) = "Position axis"
                Else
                    gRowType(groupAxes(i, k)) = "Plane / distance"
                End If
            Next k

        ElseIf roles(i) = ROLE_CONC_VALID Then

            If i = linkedRowA Or i = linkedRowB Then
                gRowType(i) = "Concentricity (linked)"
            Else
                gRowType(i) = "Concentricity"
            End If

            For k = 1 To groupAxisCount(i)

                If i = linkedRowA Or i = linkedRowB Then
                    gRowType(groupAxes(i, k)) = "Conc axis (linked)"
                Else
                    gRowType(groupAxes(i, k)) = "Conc axis"
                End If

            Next k

        End If

    Next i

End Sub

' True if the feature name matches one of the CAST_KEYWORDS.
Private Function IsCastFeature(ByVal featureName As String) As Boolean

    Dim keywords() As String
    Dim keywordNumber As Long
    Dim upperName As String

    upperName = UCase$(featureName)
    keywords = Split(CAST_KEYWORDS, ",")

    For keywordNumber = LBound(keywords) To UBound(keywords)

        If Len(keywords(keywordNumber)) > 0 Then

            If InStr(1, upperName, keywords(keywordNumber), vbBinaryCompare) > 0 Then
                IsCastFeature = True
                Exit Function
            End If

        End If

    Next keywordNumber

End Function

' True if the name is one of the sheets this macro writes.
Private Function IsOutputSheetName(ByVal sheetName As String) As Boolean

    IsOutputSheetName = _
        (sheetName = TMH_OUTPUT_SHEET Or sheetName = CLH_OUTPUT_SHEET _
         Or sheetName = TMH_CHECK_SHEET Or sheetName = CLH_CHECK_SHEET)

End Function

' Writes the check report: one row per feature with its statistics, Cpk
' against the required Cpk, out-of-spec count, trend over the run and
' the average of each fixture. Results are read-only; nothing is changed.
Private Sub WriteCheckReport( _
    ByVal outputWorkbook As Workbook, _
    ByVal sheetName As String, _
    ByRef parts() As PartRecord, _
    ByRef rawNames As Variant, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant, _
    ByVal minimumCpk As Double)

    Const HEADER_ROW As Long = 7
    Const COLUMN_COUNT As Long = 21

    Dim ws As Worksheet
    Dim outData() As Variant

    Dim numberOfFeatures As Long
    Dim numberOfParts As Long
    Dim featureNumber As Long
    Dim partNumber As Long
    Dim rowNumber As Long

    Dim nominalValue As Double
    Dim lowerSpec As Double
    Dim upperSpec As Double
    Dim haveLimits As Boolean

    Dim n As Long
    Dim total As Double
    Dim squares As Double
    Dim meanValue As Double
    Dim sigma As Double
    Dim lowestValue As Double
    Dim highestValue As Double
    Dim value As Double

    Dim fixtureTotal(1 To 2) As Double
    Dim fixtureCount(1 To 2) As Long

    Dim sumX As Double
    Dim sumXY As Double
    Dim sumXX As Double
    Dim slope As Double
    Dim runChange As Double
    Dim denominator As Double

    Dim kind As String
    Dim cpkValue As Variant
    Dim requiredCpk As Variant
    Dim statusText As String
    Dim outOfSpec As Long
    Dim checkSpec As Boolean
    Dim isUpperOnly As Boolean

    Dim featuresChecked As Long
    Dim lowCount As Long
    Dim outOfSpecFeatures As Long
    Dim kindText As String
    Dim groupValues() As Double
    Dim groupIds() As Long
    Dim partGroupIds() As Long
    Dim groupCount As Long
    Dim groupKind As Long
    Dim worstCpk As Double

    numberOfFeatures = UBound(results, 1)
    numberOfParts = UBound(parts)

    ReDim outData(1 To HEADER_ROW + numberOfFeatures, 1 To COLUMN_COUNT)

    outData(HEADER_ROW, 1) = "Feature"
    outData(HEADER_ROW, 2) = "Type"
    outData(HEADER_ROW, 3) = "Nominal"
    outData(HEADER_ROW, 4) = "Lower limit"
    outData(HEADER_ROW, 5) = "Upper limit"
    outData(HEADER_ROW, 6) = "Mean"
    outData(HEADER_ROW, 7) = "Std dev"
    outData(HEADER_ROW, 8) = "Min"
    outData(HEADER_ROW, 9) = "Max"
    outData(HEADER_ROW, 10) = "Cpk"
    outData(HEADER_ROW, 11) = "Required Cpk"
    outData(HEADER_ROW, 12) = "Cpk status"
    outData(HEADER_ROW, 13) = "Out of spec"
    outData(HEADER_ROW, 14) = "Run change (sigma)"
    outData(HEADER_ROW, 15) = "Trend"
    outData(HEADER_ROW, 16) = "Fixture 1 mean"
    outData(HEADER_ROW, 17) = "Fixture 2 mean"
    outData(HEADER_ROW, 18) = "F1 - F2"
    outData(HEADER_ROW, 19) = "Finished in"
    outData(HEADER_ROW, 20) = "Worst group Cpk"
    outData(HEADER_ROW, 21) = "Cpk per"

    For featureNumber = 1 To numberOfFeatures

        rowNumber = HEADER_ROW + featureNumber
        kind = gRowType(featureNumber)

        If Len(kind) > 0 Then

            'Machine / fixture of the operation that finishes this feature.
            UseOperation gRowOpIndex(featureNumber)

            outData(rowNumber, 1) = CleanName(rawNames(featureNumber))
            outData(rowNumber, 2) = kind
            outData(rowNumber, 19) = gRowOp(featureNumber)

            haveLimits = TryGetFeatureLimits( _
                nominals(featureNumber), uppers(featureNumber), _
                lowers(featureNumber), nominalValue, lowerSpec, upperSpec)

            If haveLimits Then
                outData(rowNumber, 3) = nominalValue
                outData(rowNumber, 4) = lowerSpec
                outData(rowNumber, 5) = upperSpec
            End If

            'Statistics of the generated values.
            n = 0
            total = 0
            squares = 0
            fixtureTotal(1) = 0
            fixtureTotal(2) = 0
            fixtureCount(1) = 0
            fixtureCount(2) = 0
            sumX = 0
            sumXY = 0
            sumXX = 0
            outOfSpec = 0

            checkSpec = haveLimits And (kind <> "TP axis") _
                        And (kind <> "Conc axis") And (kind <> "Conc axis (linked)")

            For partNumber = 1 To numberOfParts

                If Not IsError(results(featureNumber, partNumber)) Then

                    If IsNumeric(results(featureNumber, partNumber)) _
                       And Not IsEmpty(results(featureNumber, partNumber)) Then

                        value = CDbl(results(featureNumber, partNumber))

                        n = n + 1
                        total = total + value

                        If n = 1 Then
                            lowestValue = value
                            highestValue = value
                        Else
                            If value < lowestValue Then lowestValue = value
                            If value > highestValue Then highestValue = value
                        End If

                        fixtureTotal(gFixture(partNumber)) = _
                            fixtureTotal(gFixture(partNumber)) + value
                        fixtureCount(gFixture(partNumber)) = _
                            fixtureCount(gFixture(partNumber)) + 1

                        sumX = sumX + partNumber
                        sumXY = sumXY + partNumber * value
                        sumXX = sumXX + CDbl(partNumber) * partNumber

                        If checkSpec Then

                            If value < lowerSpec - 0.000000001 _
                               Or value > upperSpec + 0.000000001 Then
                                outOfSpec = outOfSpec + 1
                            End If

                        End If

                    End If

                End If

            Next partNumber

            If n >= 2 Then

                meanValue = total / n

                For partNumber = 1 To numberOfParts

                    If Not IsError(results(featureNumber, partNumber)) Then

                        If IsNumeric(results(featureNumber, partNumber)) _
                           And Not IsEmpty(results(featureNumber, partNumber)) Then

                            squares = squares + _
                                (CDbl(results(featureNumber, partNumber)) - meanValue) ^ 2

                        End If

                    End If

                Next partNumber

                sigma = Sqr(squares / (n - 1))

                outData(rowNumber, 6) = meanValue
                outData(rowNumber, 7) = sigma
                outData(rowNumber, 8) = lowestValue
                outData(rowNumber, 9) = highestValue

                If checkSpec Then outData(rowNumber, 13) = outOfSpec

                If fixtureCount(1) > 0 Then
                    outData(rowNumber, 16) = fixtureTotal(1) / fixtureCount(1)
                End If

                If fixtureCount(2) > 0 Then
                    outData(rowNumber, 17) = fixtureTotal(2) / fixtureCount(2)
                End If

                If fixtureCount(1) > 0 And fixtureCount(2) > 0 Then
                    outData(rowNumber, 18) = _
                        fixtureTotal(1) / fixtureCount(1) - fixtureTotal(2) / fixtureCount(2)
                End If

                'Trend: straight-line change over the whole run, in sigma.
                denominator = n * sumXX - sumX * sumX

                If sigma > 0 And denominator > 0 Then

                    slope = (n * sumXY - sumX * total) / denominator
                    runChange = slope * (numberOfParts - 1) / sigma

                    outData(rowNumber, 14) = runChange

                    If runChange > TREND_FLAT_LIMIT Then
                        outData(rowNumber, 15) = "Rising"
                    ElseIf runChange < -TREND_FLAT_LIMIT Then
                        outData(rowNumber, 15) = "Falling"
                    Else
                        outData(rowNumber, 15) = "Flat"
                    End If

                End If

                'Cpk: upper limit only for TP and concentricity, two-sided otherwise.
                cpkValue = "-"
                requiredCpk = "-"
                statusText = "-"

                isUpperOnly = (kind = "TP (DRF)" Or kind = "Concentricity" _
                               Or kind = "Concentricity (linked)")

                If haveLimits And sigma > 0 And checkSpec _
                   And Not NumbersAreEqual(lowerSpec, upperSpec) Then

                    If isUpperOnly Then
                        cpkValue = (upperSpec - meanValue) / (3# * sigma)
                    Else
                        cpkValue = MinimumValue(upperSpec - meanValue, _
                                                meanValue - lowerSpec) / (3# * sigma)
                    End If

                    'Worst group: machine for diameters, machine + fixture for
                    'positions and other features, all parts for cast/temperature.
                    Select Case kind
                        Case "Diameter": groupKind = GROUP_MACHINE
                        Case "Cast (die)", "Temperature": groupKind = GROUP_ALL
                        Case Else: groupKind = GROUP_STATION
                    End Select

                    groupCount = BuildGroupIds(groupKind, partGroupIds, numberOfParts)
                    groupIds = CompactGroupIds(results, featureNumber, numberOfParts, _
                                               partGroupIds, groupValues)

                    worstCpk = GroupMinimumCpk(groupValues, groupIds, n, groupCount, _
                                               isUpperOnly, lowerSpec, upperSpec)

                    If worstCpk < 1E+29 Then outData(rowNumber, 20) = worstCpk

                    Select Case groupKind
                        Case GROUP_MACHINE: outData(rowNumber, 21) = "Machine"
                        Case GROUP_STATION: outData(rowNumber, 21) = "Machine + fixture"
                        Case Else: outData(rowNumber, 21) = "All parts"
                    End Select

                    Select Case kind

                        Case "Concentricity"
                            requiredCpk = CONC_MIN_CPK

                        Case "Concentricity (linked)"
                            requiredCpk = "-"

                        Case Else
                            requiredCpk = RequiredCpkForBand( _
                                upperSpec - lowerSpec, minimumCpk)

                    End Select

                    If IsNumeric(requiredCpk) Then

                        featuresChecked = featuresChecked + 1

                        If worstCpk >= requiredCpk - 0.005 Then
                            statusText = "OK"
                        Else
                            statusText = "LOW"
                            lowCount = lowCount + 1
                        End If

                    Else

                        statusText = "Not enforced"

                    End If

                End If

                outData(rowNumber, 10) = cpkValue
                outData(rowNumber, 11) = requiredCpk
                outData(rowNumber, 12) = statusText

                If outOfSpec > 0 Then outOfSpecFeatures = outOfSpecFeatures + 1

            End If

        End If

    Next featureNumber

    UseOperation 1

    outData(1, 1) = "CHECK REPORT - " & sheetName
    outData(2, 1) = "Parts: " & numberOfParts & "    Features reported: " & _
                    featuresChecked & " with a Cpk requirement"
    outData(3, 1) = "Worst machine / machine+fixture Cpk below its requirement: " & lowCount
    outData(4, 1) = "Features with parts out of spec: " & outOfSpecFeatures
    outData(5, 1) = "Cpk status is judged on the worst group: each machine for diameters, " & _
                    "each machine+fixture for other features (groups of " & MIN_GROUP_PARTS & _
                    "+ parts; all parts if none). The Cpk column is all parts together. " & _
                    "Cpk uses the upper limit only for TP and concentricity rows; " & _
                    "axis rows have no Cpk requirement. Trend = straight-line change " & _
                    "over the run in sigma (Rising/Falling above " & _
                    Format(TREND_FLAT_LIMIT, "0.0") & ")."

    Set ws = GetOutputSheet(outputWorkbook, sheetName)

    ws.Range(ws.Cells(1, 1), ws.Cells(HEADER_ROW + numberOfFeatures, COLUMN_COUNT)).Value2 = outData

    ws.Range(ws.Cells(HEADER_ROW + 1, 3), _
             ws.Cells(HEADER_ROW + numberOfFeatures, 9)).NumberFormat = "0.0000"
    ws.Range(ws.Cells(HEADER_ROW + 1, 10), _
             ws.Cells(HEADER_ROW + numberOfFeatures, 11)).NumberFormat = "0.00"
    ws.Range(ws.Cells(HEADER_ROW + 1, 14), _
             ws.Cells(HEADER_ROW + numberOfFeatures, 14)).NumberFormat = "0.00"
    ws.Range(ws.Cells(HEADER_ROW + 1, 16), _
             ws.Cells(HEADER_ROW + numberOfFeatures, 18)).NumberFormat = "0.0000"
    ws.Range(ws.Cells(HEADER_ROW + 1, 20), _
             ws.Cells(HEADER_ROW + numberOfFeatures, 20)).NumberFormat = "0.00"

    ws.Range(ws.Cells(1, 1), ws.Cells(1, 1)).Font.Bold = True
    ws.Range(ws.Cells(HEADER_ROW, 1), ws.Cells(HEADER_ROW, COLUMN_COUNT)).Font.Bold = True

    'Highlight problems: LOW status and parts out of spec.
    For featureNumber = 1 To numberOfFeatures

        rowNumber = HEADER_ROW + featureNumber

        If outData(rowNumber, 12) = "LOW" Then
            ws.Cells(rowNumber, 12).Interior.Color = RGB(255, 199, 206)
        End If

        If IsNumeric(outData(rowNumber, 13)) And Not IsEmpty(outData(rowNumber, 13)) Then
            If outData(rowNumber, 13) > 0 Then
                ws.Cells(rowNumber, 13).Interior.Color = RGB(255, 199, 206)
            End If
        End If

    Next featureNumber

    ws.Range(ws.Cells(HEADER_ROW, 1), _
             ws.Cells(HEADER_ROW + numberOfFeatures, COLUMN_COUNT)).AutoFilter

    ws.Range(ws.Columns(2), ws.Columns(COLUMN_COUNT)).AutoFit
    ws.Columns(1).ColumnWidth = 60

End Sub

' Generates the TEMP_START / TEMP_END rows (see TEMP_ constants).
' Rows found are marked ROLE_TEMP so the normal generation skips them.
Private Sub GenerateTemperatureRows( _
    ByRef parts() As PartRecord, _
    ByRef featureNames() As String, _
    ByRef lastWords() As String, _
    ByRef roles() As Long, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant, _
    ByVal numberOfParts As Long)

    Dim startRow(1 To 4) As Long        '1 = X, 2 = Y, 3 = Z, 4 = M
    Dim endRow(1 To 4) As Long
    Dim rowNumber As Long
    Dim slot As Long
    Dim upperName As String
    Dim isStart As Boolean
    Dim isEnd As Boolean
    Dim anyRows As Boolean

    Dim dayOffset() As Double
    Dim sensorOffset(1 To 3) As Double
    Dim dayNumber As Long
    Dim sensorNumber As Long
    Dim partNumber As Long

    Dim secs As Long
    Dim hourOfDay As Double
    Dim noiseSd As Double
    Dim baseTemp As Double
    Dim nominalValue As Double
    Dim lowerSpec As Double
    Dim upperSpec As Double
    Dim startTemp As Double
    Dim endTemp As Double
    Dim reading As Double
    Dim total As Double
    Dim phase As Long              '1 = start, 2 = end
    Dim rowToWrite As Long

    For rowNumber = 1 To UBound(featureNames)

        If Len(featureNames(rowNumber)) > 0 Then

            upperName = UCase$(featureNames(rowNumber))
            isStart = (Left$(upperName, Len(TEMP_START_NAME)) = TEMP_START_NAME)
            isEnd = (Left$(upperName, Len(TEMP_END_NAME)) = TEMP_END_NAME)

            If isStart Or isEnd Then

                slot = 0

                Select Case lastWords(rowNumber)
                    Case "X": slot = 1
                    Case "Y": slot = 2
                    Case "Z": slot = 3
                    Case TEMP_MEAN_WORD: slot = 4
                End Select

                If slot > 0 Then

                    If isStart Then
                        startRow(slot) = rowNumber
                    Else
                        endRow(slot) = rowNumber
                    End If

                    roles(rowNumber) = ROLE_TEMP
                    anyRows = True

                End If

            End If

        End If

    Next rowNumber

    If Not anyRows Then Exit Sub

    'Nominal and limits come from the first temperature row found.
    rowToWrite = 0

    For slot = 1 To 4
        If startRow(slot) > 0 And rowToWrite = 0 Then rowToWrite = startRow(slot)
        If endRow(slot) > 0 And rowToWrite = 0 Then rowToWrite = endRow(slot)
    Next slot

    If Not TryGetFeatureLimits(nominals(rowToWrite), uppers(rowToWrite), _
                               lowers(rowToWrite), nominalValue, _
                               lowerSpec, upperSpec) Then

        'Cannot read the limits: treat the rows as normal features.
        For slot = 1 To 4
            If startRow(slot) > 0 Then roles(startRow(slot)) = ROLE_NONE
            If endRow(slot) > 0 Then roles(endRow(slot)) = ROLE_NONE
        Next slot

        Exit Sub

    End If

    'Slowly changing daily offset (carries over from the previous day).
    ReDim dayOffset(0 To gTotalDays - 1)

    dayOffset(0) = MinimumValue(MaximumValue( _
        TEMP_DAILY_SD * RandomStandardNormal(), -TEMP_LEVEL_LIMIT), TEMP_LEVEL_LIMIT)

    For dayNumber = 1 To gTotalDays - 1

        dayOffset(dayNumber) = MinimumValue(MaximumValue( _
            TEMP_DAILY_PERSISTENCE * dayOffset(dayNumber - 1) + _
            TEMP_DAILY_SD * RandomStandardNormal(), _
            -TEMP_LEVEL_LIMIT), TEMP_LEVEL_LIMIT)

    Next dayNumber

    'Each sensor has its own fixed offset for the whole run.
    For sensorNumber = 1 To 3
        sensorOffset(sensorNumber) = (Rnd() - 0.5) * TEMP_SENSOR_SPREAD
    Next sensorNumber

    For partNumber = 1 To numberOfParts

        secs = parts(partNumber).secondsOfDay
        hourOfDay = secs / 3600#

        If IsNightShift(secs) Then
            noiseSd = TEMP_NOISE_NIGHT
        Else
            noiseSd = TEMP_NOISE_DAY
        End If

        'Warmest in the afternoon, coolest in the early hours.
        baseTemp = nominalValue + dayOffset(gDayIndex(partNumber)) + _
                   TEMP_DAY_CYCLE * Cos(2# * PI_VALUE * (hourOfDay - TEMP_PEAK_HOUR) / 24#)

        startTemp = baseTemp + noiseSd * RandomStandardNormal()

        endTemp = startTemp + MaximumValue( _
            TEMP_RISE_MEAN + TEMP_RISE_SD * RandomStandardNormal(), 0#)

        For phase = 1 To 2

            total = 0

            For sensorNumber = 1 To 3

                If phase = 1 Then
                    reading = startTemp
                    rowToWrite = startRow(sensorNumber)
                Else
                    reading = endTemp
                    rowToWrite = endRow(sensorNumber)
                End If

                reading = reading + sensorOffset(sensorNumber) + _
                          TEMP_SENSOR_NOISE * RandomStandardNormal()

                reading = Round(MinimumValue(MaximumValue( _
                    reading, lowerSpec), upperSpec), OUTPUT_DECIMALS)

                total = total + reading

                If rowToWrite > 0 Then results(rowToWrite, partNumber) = reading

            Next sensorNumber

            If phase = 1 Then
                rowToWrite = startRow(4)
            Else
                rowToWrite = endRow(4)
            End If

            If rowToWrite > 0 Then
                results(rowToWrite, partNumber) = Round(total / 3#, OUTPUT_DECIMALS)
            End If

        Next phase

    Next partNumber

End Sub

' Reads machine / fixture of every part for EVERY operation, plus day and die,
' into module arrays. UseOperation then selects the operation a feature is
' finished in (fixture trends, machine averages follow that operation).
Private Sub SetStructureFromParts( _
    ByRef parts() As PartRecord, _
    ByVal isTransmission As Boolean)

    Dim numberOfParts As Long
    Dim partNumber As Long
    Dim firstDay As Long
    Dim machineNumber As Long
    Dim fixtureNumber As Long

    numberOfParts = UBound(parts)

    ReDim gMachine(1 To numberOfParts)
    ReDim gFixture(1 To numberOfParts)
    ReDim gDayIndex(1 To numberOfParts)
    ReDim gStation(1 To numberOfParts)
    ReDim gDie(1 To numberOfParts)
    ReDim gHourOfDay(1 To numberOfParts)
    ReDim gMachineOp(1 To 3, 1 To numberOfParts)
    ReDim gFixtureOp(1 To 3, 1 To numberOfParts)

    If isTransmission Then
        gMachineCountOp(1) = TMH_OP30_MACHINES
        gMachineCountOp(2) = TMH_OP20_MACHINES
        gMachineCountOp(3) = TMH_OP10_MACHINES
    Else
        gMachineCountOp(1) = CLH_OP20_MACHINES
        gMachineCountOp(2) = CLH_OP10_MACHINES
        gMachineCountOp(3) = CLH_OP10_MACHINES
    End If

    firstDay = parts(1).machiningDate
    gTotalDays = parts(numberOfParts).machiningDate - firstDay + 1

    For partNumber = 1 To numberOfParts

        gDayIndex(partNumber) = parts(partNumber).machiningDate - firstDay
        gDie(partNumber) = parts(partNumber).dieNumber
        gHourOfDay(partNumber) = parts(partNumber).secondsOfDay / 3600#

        'Operation 1: the last operation.
        gMachineOp(1, partNumber) = parts(partNumber).lastOpMachine
        gFixtureOp(1, partNumber) = parts(partNumber).lastOpFixture

        'Operation 2: first upstream operation (OP20 for TMH, OP10 for CLH).
        ParseOpLabel parts(partNumber).upstreamLabel1, machineNumber, fixtureNumber
        gMachineOp(2, partNumber) = machineNumber
        gFixtureOp(2, partNumber) = fixtureNumber

        'Operation 3: second upstream operation (OP10 for TMH only).
        If isTransmission Then
            ParseOpLabel parts(partNumber).upstreamLabel2, machineNumber, fixtureNumber
        End If

        gMachineOp(3, partNumber) = machineNumber
        gFixtureOp(3, partNumber) = fixtureNumber

    Next partNumber

    gUseStructure = USE_MACHINE_FIXTURE_EFFECTS

    UseOperation 1

End Sub

' Splits a label such as "20.3 F2" into machine 3 and fixture 2.
Private Sub ParseOpLabel( _
    ByVal labelText As String, _
    ByRef machineNumber As Long, _
    ByRef fixtureNumber As Long)

    Dim dotPosition As Long
    Dim fixturePosition As Long

    machineNumber = 1
    fixtureNumber = 1

    dotPosition = InStr(1, labelText, ".")
    fixturePosition = InStr(1, labelText, " F")

    If dotPosition = 0 Or fixturePosition <= dotPosition Then Exit Sub

    machineNumber = CLng(Val(Mid$(labelText, dotPosition + 1, _
                                  fixturePosition - dotPosition - 1)))
    fixtureNumber = CLng(Val(Mid$(labelText, fixturePosition + 2)))

    If machineNumber < 1 Then machineNumber = 1
    If fixtureNumber < 1 Or fixtureNumber > 2 Then fixtureNumber = 1

End Sub

' Selects the operation (1 = last, 2 = first upstream, 3 = second upstream)
' whose machine and fixture the next feature will follow.
Private Sub UseOperation(ByVal operationIndex As Long)

    Dim partNumber As Long

    If operationIndex < 1 Or operationIndex > 3 Then operationIndex = 1

    gMachineCount = gMachineCountOp(operationIndex)
    gStationCount = gMachineCount * 2

    For partNumber = 1 To UBound(gMachine)

        gMachine(partNumber) = gMachineOp(operationIndex, partNumber)
        gFixture(partNumber) = gFixtureOp(operationIndex, partNumber)
        gStation(partNumber) = (gMachine(partNumber) - 1) * 2 + gFixture(partNumber)

    Next partNumber

End Sub

' Operation (1 = last, 2 = first upstream, 3 = second upstream) that finishes
' the feature, from the hole/face IDs in its name and the tool-list tables.
Private Function FinishingOpIndex( _
    ByVal featureName As String, _
    ByVal isTransmission As Boolean) As Long

    Dim upperName As String
    Dim position As Long
    Dim idLength As Long
    Dim holeId As String
    Dim foundId As Boolean

    upperName = UCase$(featureName)
    FinishingOpIndex = 1

    'Does the name contain at least one hole/face ID?
    position = 1

    Do While position <= Len(upperName)

        If TryReadHoleId(upperName, position, holeId, idLength) Then
            foundId = True
            Exit Do
        End If

        position = position + 1

    Loop

    If foundId Then

        FinishingOpIndex = LowestIdOperation(upperName, isTransmission)

    Else

        'Names without an ID: last-operation datums first, then first-operation datums.
        If NameHasPiece(upperName, LAST_OP_NAME_PIECES) Then Exit Function

        If NameHasPiece(upperName, FIRST_OP_NAME_PIECES) Then
            If isTransmission Then
                FinishingOpIndex = 3
            Else
                FinishingOpIndex = 2
            End If
        End If

    End If

End Function

' True when the name contains any piece of the comma-separated list.
Private Function NameHasPiece(ByVal upperName As String, ByVal pieceList As String) As Boolean

    Dim pieces() As String
    Dim pieceNumber As Long

    pieces = Split(pieceList, ",")

    For pieceNumber = LBound(pieces) To UBound(pieces)
        If Len(pieces(pieceNumber)) > 0 Then
            If InStr(1, upperName, pieces(pieceNumber), vbBinaryCompare) > 0 Then
                NameHasPiece = True
                Exit Function
            End If
        End If
    Next pieceNumber

End Function


' Lowest operation index (= latest operation) among all IDs in the name.
Private Function LowestIdOperation( _
    ByVal upperName As String, _
    ByVal isTransmission As Boolean) As Long

    Dim position As Long
    Dim idLength As Long
    Dim holeId As String
    Dim idOperation As Long

    LowestIdOperation = 3
    position = 1

    Do While position <= Len(upperName)

        If TryReadHoleId(upperName, position, holeId, idLength) Then

            idOperation = 1

            If isTransmission Then

                If InStr(1, "," & TMH_OP10_IDS & ",", "," & holeId & ",", vbBinaryCompare) > 0 Then
                    idOperation = 3
                ElseIf InStr(1, "," & TMH_OP20_IDS & ",", "," & holeId & ",", vbBinaryCompare) > 0 Then
                    idOperation = 2
                End If

            Else

                If InStr(1, "," & CLH_OP10_IDS & ",", "," & holeId & ",", vbBinaryCompare) > 0 Then
                    idOperation = 2
                End If

            End If

            If idOperation < LowestIdOperation Then LowestIdOperation = idOperation

            position = position + idLength

        Else

            position = position + 1

        End If

    Loop

    If Not isTransmission And LowestIdOperation > 2 Then LowestIdOperation = 2

End Function

' Reads a hole/face ID (1-2 digits, H or F, 3-4 digits) starting at position.
' The character before must not be a letter or digit, and no digit may follow.
Private Function TryReadHoleId( _
    ByVal upperName As String, _
    ByVal position As Long, _
    ByRef holeId As String, _
    ByRef idLength As Long) As Boolean

    Dim previousChar As String
    Dim digitsBefore As Long
    Dim digitsAfter As Long
    Dim scan As Long
    Dim ch As String

    TryReadHoleId = False

    If position > 1 Then
        previousChar = Mid$(upperName, position - 1, 1)
        If (previousChar >= "A" And previousChar <= "Z") _
           Or (previousChar >= "0" And previousChar <= "9") Then Exit Function
    End If

    scan = position

    Do While scan <= Len(upperName) And digitsBefore < 3
        ch = Mid$(upperName, scan, 1)
        If ch < "0" Or ch > "9" Then Exit Do
        digitsBefore = digitsBefore + 1
        scan = scan + 1
    Loop

    If digitsBefore < 1 Or digitsBefore > 2 Then Exit Function
    If scan > Len(upperName) Then Exit Function

    ch = Mid$(upperName, scan, 1)
    If ch <> "H" And ch <> "F" Then Exit Function

    scan = scan + 1

    Do While scan <= Len(upperName) And digitsAfter < 5
        ch = Mid$(upperName, scan, 1)
        If ch < "0" Or ch > "9" Then Exit Do
        digitsAfter = digitsAfter + 1
        scan = scan + 1
    Loop

    If digitsAfter < 3 Or digitsAfter > 4 Then Exit Function

    idLength = digitsBefore + 1 + digitsAfter
    holeId = Mid$(upperName, position, idLength)
    TryReadHoleId = True

End Function

' "OP30" etc. for operation index 1-3 of the product.
Private Function OperationText( _
    ByVal operationIndex As Long, _
    ByVal isTransmission As Boolean) As String

    If isTransmission Then
        OperationText = Choose(operationIndex, "OP30", "OP20", "OP10")
    Else
        OperationText = Choose(operationIndex, "OP20", "OP10", "OP10")
    End If

End Function

'===============================================================
' FINAL SHEET
'===============================================================

' One row per part, one column per feature:
'   Date | Time | DIE NUMBER | MC_DATE | [OP30] | OP20 | OP10 |
'   BENCHNUMBER | Labels | features...
' Rows 2-4 hold Nominal / Upper Tol / Lower Tol, parts start in row 5.
' (Clutch has no OP30 column: its last operation is OP20.)
Private Sub WriteFinalSheet( _
    ByVal outputWorkbook As Workbook, _
    ByVal sheetName As String, _
    ByVal isTransmission As Boolean, _
    ByRef parts() As PartRecord, _
    ByRef rawNames As Variant, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant)

    Dim ws As Worksheet
    Dim outData() As Variant

    Dim numberOfParts As Long
    Dim numberOfFeatures As Long
    Dim operationColumns As Long
    Dim benchCol As Long
    Dim labelCol As Long
    Dim firstFeatureCol As Long
    Dim totalCols As Long
    Dim totalRows As Long

    Dim partNumber As Long
    Dim featureNumber As Long
    Dim rowNumber As Long
    Dim colNumber As Long
    Dim secs As Long

    numberOfParts = UBound(parts)
    numberOfFeatures = UBound(results, 1)

    If isTransmission Then
        operationColumns = 3        'OP30, OP20, OP10
    Else
        operationColumns = 2        'OP20, OP10
    End If

    benchCol = 4 + operationColumns + 1
    labelCol = benchCol + 1
    firstFeatureCol = labelCol + 1
    totalCols = firstFeatureCol + numberOfFeatures - 1
    totalRows = 4 + numberOfParts

    ReDim outData(1 To totalRows, 1 To totalCols)

    '-----------------------------------------------------------
    ' Header and the three specification rows
    '-----------------------------------------------------------

    outData(1, 1) = "Date"
    outData(1, 2) = "Time"
    outData(1, 3) = "DIE NUMBER"
    outData(1, 4) = "MC_DATE"

    If isTransmission Then
        outData(1, 5) = "OP30"
        outData(1, 6) = "OP20"
        outData(1, 7) = "OP10"
    Else
        outData(1, 5) = "OP20"
        outData(1, 6) = "OP10"
    End If

    outData(1, benchCol) = "BENCHNUMBER"
    outData(1, labelCol) = "Labels"
    outData(2, labelCol) = "Nominal"
    outData(3, labelCol) = "Upper Tol"
    outData(4, labelCol) = "Lower Tol"

    For featureNumber = 1 To numberOfFeatures

        colNumber = firstFeatureCol + featureNumber - 1

        outData(1, colNumber) = CleanName(rawNames(featureNumber))
        outData(2, colNumber) = nominals(featureNumber)
        outData(3, colNumber) = uppers(featureNumber)
        outData(4, colNumber) = lowers(featureNumber)

        For partNumber = 1 To numberOfParts
            outData(4 + partNumber, colNumber) = results(featureNumber, partNumber)
        Next partNumber

    Next featureNumber

    '-----------------------------------------------------------
    ' One row per part
    '-----------------------------------------------------------

    For partNumber = 1 To numberOfParts

        rowNumber = 4 + partNumber
        secs = parts(partNumber).secondsOfDay

        outData(rowNumber, 1) = CDate(parts(partNumber).measurementDate)
        outData(rowNumber, 2) = TimeSerial(secs \ 3600, (secs \ 60) Mod 60, secs Mod 60)
        outData(rowNumber, 3) = parts(partNumber).dieNumber
        outData(rowNumber, 4) = Format(CDate(parts(partNumber).machiningDate), MC_DATE_FORMAT)

        outData(rowNumber, 5) = parts(partNumber).lastOpLabel
        outData(rowNumber, 6) = parts(partNumber).upstreamLabel1

        If isTransmission Then
            outData(rowNumber, 7) = parts(partNumber).upstreamLabel2
        End If

        outData(rowNumber, benchCol) = parts(partNumber).dmc
        outData(rowNumber, labelCol) = "Part " & partNumber

    Next partNumber

    '-----------------------------------------------------------
    ' Write the sheet ONCE (text columns are formatted first)
    '-----------------------------------------------------------

    Set ws = GetOutputSheet(outputWorkbook, sheetName)

    ws.Columns(1).NumberFormat = "dd/mm/yyyy"
    ws.Columns(2).NumberFormat = "h:mm:ss"
    ws.Columns(4).NumberFormat = "@"                 'MC_DATE as text
    ws.Columns(benchCol).NumberFormat = "@"          'BENCHNUMBER as text

    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows, totalCols)).Value2 = outData

    ws.Range(ws.Columns(1), ws.Columns(labelCol)).AutoFit

End Sub

' Gets (or creates) the output sheet and clears it.
Private Function GetOutputSheet( _
    ByVal targetWorkbook As Workbook, _
    ByVal sheetName As String) As Worksheet

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = targetWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then

        Set ws = targetWorkbook.Worksheets.Add( _
            After:=targetWorkbook.Worksheets(targetWorkbook.Worksheets.Count))

        ws.Name = sheetName

    End If

    ws.Cells.Clear

    Set GetOutputSheet = ws

End Function

Private Function SheetHasData( _
    ByVal targetWorkbook As Workbook, _
    ByVal sheetName As String) As Boolean

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = targetWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    SheetHasData = (WorksheetFunction.CountA(ws.UsedRange) > 0)

End Function

Private Function ProductSummary( _
    ByVal productName As String, _
    ByVal sheetName As String, _
    ByVal numberOfParts As Long) As String

    ProductSummary = _
        productName & " -> sheets '" & sheetName & "'" & vbCrLf & _
        "   Parts: " & numberOfParts & vbCrLf & _
        "   Standard features: " & gGeneratedFeatureCount & _
        " (diameters: " & gGeneratedDiameterCount & ")" & vbCrLf & _
        "   TP groups: " & gGeneratedPositionCount & vbCrLf & _
        "   Concentricity groups: " & gGeneratedConcCount & _
        IIf(gLinkedPairCount > 0, " (incl. linked pair, Cpk not enforced)", "") & vbCrLf & _
        "   Skipped features: " & gSkippedFeatureCount & vbCrLf & _
        "   Invalid TP groups: " & gInvalidPositionCount & vbCrLf & _
        "   DRF rows without axes: " & gLonelyPositionCount & vbCrLf & _
        "   Cpk lowered by tier table: " & gLoweredCpk & vbCrLf & _
        "   Could not reach required Cpk: " & gBelowMinCpk & vbCrLf & vbCrLf

End Function

'===============================================================
' SCHEDULE HELPERS
'===============================================================

' Builds a DMC number: <prefix><die>DD M YY ****
'  prefix = fixed per product, die = 2-digit die number,
'  DD = cast day (2 digits), M = cast month (1-9, O, X, Y for Oct/Nov/Dec),
'  YY = cast year (2 digits), **** = random 4-digit part number.
'  The cast date is MIN_CAST_DAYS..MAX_CAST_DAYS before the measurement date.
'  Each DMC is unique across the whole run.
Private Function MakeDMC(prefix As String, die As String, measDate As Long, used As Collection) As String
    Dim castDate As Date, dmc As String, ok As Boolean
    castDate = CDate(measDate - RandBetween(MIN_CAST_DAYS, MAX_CAST_DAYS))

    Do
        dmc = prefix & die & Format(Day(castDate), "00") & Mid("123456789OXY", Month(castDate), 1) & _
              Format(Year(castDate) Mod 100, "00") & Format(RandBetween(0, 9999), "0000")
        ok = True
        On Error Resume Next
        used.Add dmc, dmc               ' key = DMC; errors if it already exists
        If Err.Number <> 0 Then ok = False
        Err.Clear
        On Error GoTo 0
    Loop Until ok

    MakeDMC = dmc
End Function

' Picks a random die from a comma-separated list, different from 'avoid' if given
Private Function PickDie(dieList As String, avoid As String) As String
    Dim dies() As String, d As String
    dies = Split(dieList, ",")
    Do
        d = Trim(dies(RandBetween(0, UBound(dies))))
    Loop While d = avoid And UBound(dies) > 0
    PickDie = d
End Function

' Die for one sample: the day's die, or (rarely) a different one
Private Function SampleDie(dieList As String, dayDie As String) As String
    If Rnd < DIE_CHANGE_CHANCE Then
        SampleDie = PickDie(dieList, dayDie)
    Else
        SampleDie = dayDie
    End If
End Function

' Program runs (>= 1h30), then a changeover to load the next part:
' 5-15 min on day shift, 5-30 min on night shift
Private Sub AdvanceTime(ByRef secs As Long)
    secs = secs + RandBetween(MIN_GAP_MIN * 60, MAX_GAP_MIN * 60)
    If IsNightShift(secs) Then
        secs = secs + RandBetween(NIGHT_MIN_CHANGEOVER * 60, NIGHT_MAX_CHANGEOVER * 60)
    Else
        secs = secs + RandBetween(MIN_CHANGEOVER_MIN * 60, MAX_CHANGEOVER_MIN * 60)
    End If
End Sub

' Returns 'count' random labels like "20.3 F2" for an upstream op.
' Machine and fixture are picked fully at random for each sample
' (the same machine+fixture can come up more than once a day).
Private Function UpstreamLabels(prefix As String, nMachines As Long, count As Long) As String()
    Dim result() As String, i As Long
    ReDim result(1 To count)
    For i = 1 To count
        result(i) = prefix & "." & RandBetween(1, nMachines) & " F" & RandBetween(1, 2)
    Next i
    UpstreamLabels = result
End Function

' Returns numbers 1..n in random order (Fisher-Yates shuffle)
Private Function ShuffledNumbers(n As Long) As Long()
    Dim a() As Long, i As Long, j As Long, tmp As Long
    ReDim a(1 To n)
    For i = 1 To n: a(i) = i: Next i
    For i = n To 2 Step -1
        j = RandBetween(1, i)
        tmp = a(i): a(i) = a(j): a(j) = tmp
    Next i
    ShuffledNumbers = a
End Function

' True if the given time (seconds after midnight, may exceed 86400) is in night shift
Private Function IsNightShift(secs As Long) As Boolean
    Dim tod As Long
    tod = secs Mod 86400
    IsNightShift = (tod >= MinutesOf(NIGHT_START) * 60) Or (tod < MinutesOf(NIGHT_END) * 60)
End Function

Private Function MinutesOf(hhmm As String) As Long
    Dim tv As Date
    tv = TimeValue(hhmm)
    MinutesOf = Hour(tv) * 60 + Minute(tv)
End Function

Private Function AskDate(prompt As String, ByRef result As Date) As Boolean
    Dim s As String
    s = InputBox(prompt, "Measurement schedule", Format(Date, "dd/mm/yyyy"))
    If Len(s) = 0 Then Exit Function
    If Not IsDate(s) Then
        MsgBox "'" & s & "' is not a valid date.", vbExclamation
        Exit Function
    End If
    result = CDate(s)
    AskDate = True
End Function

'===============================================================
' FEATURE DATA GENERATION
'===============================================================

Private Function GenerateStandardFeature( _
    ByVal rowIndex As Long, _
    ByVal isDiameter As Boolean, _
    ByVal featureName As String, _
    ByVal operationIndex As Long, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant, _
    ByVal numberOfParts As Long, _
    ByVal minimumCpk As Double) As Boolean

    Dim nominal As Double
    Dim lowerSpec As Double
    Dim upperSpec As Double

    Dim featureCpk As Double
    Dim requiredCpk As Double
    Dim processMean As Double
    Dim standardDeviation As Double

    Dim series() As Double
    Dim bestSeries() As Double
    Dim observedCpk As Double
    Dim bestCpk As Double
    Dim accepted As Boolean
    Dim groupIds() As Long
    Dim groupCount As Long
    Dim groupKind As Long
    Dim spreadScale As Double
    Dim cpkGap As Double
    Dim bestGap As Double

    Dim featureCp As Double
    Dim diameterTool As String
    Dim toolSlot As Long
    Dim ownNoise As Double
    Dim offsetRoom As Double
    Dim offsetFraction As Double
    Dim offsetScore As Double
    Dim halfBand As Double

    Dim partNumber As Long
    Dim attempt As Long

    GenerateStandardFeature = False

    If Not TryGetFeatureLimits( _
            nominals(rowIndex), uppers(rowIndex), lowers(rowIndex), _
            nominal, lowerSpec, upperSpec) Then

        Exit Function

    End If

    'Zero-width tolerance: every part equals nominal.
    If NumbersAreEqual(lowerSpec, upperSpec) Then

        For partNumber = 1 To numberOfParts
            results(rowIndex, partNumber) = nominal
        Next partNumber

        GenerateStandardFeature = True
        Exit Function

    End If

    ReDim series(1 To numberOfParts)
    ReDim bestSeries(1 To numberOfParts)
    bestGap = 1E+30

    'Required Cpk = the minimum, or lower if the tier table says so
    'for this tolerance band.
    requiredCpk = RequiredCpkForBand(upperSpec - lowerSpec, minimumCpk)

    If requiredCpk < minimumCpk Then gLoweredCpk = gLoweredCpk + 1

    'Spread capability Cp, then the off-centre room it leaves above the
    'requirement. The shared tool/op score decides how much of that room is
    'used, and on which side.
    halfBand = (upperSpec - lowerSpec) / 2#
    featureCp = requiredCpk + CP_SPREAD * FeatureCpDraw(isDiameter, operationIndex, _
                                                        nominal, lowerSpec, upperSpec)
    offsetRoom = 1# - requiredCpk / featureCp

    offsetScore = FeatureOffsetScore(featureName, isDiameter, operationIndex, _
                                     nominal, lowerSpec, upperSpec)

    offsetFraction = offsetScore / OFFSET_SCORE_SCALE
    If offsetFraction > 1# Then offsetFraction = 1#
    If offsetFraction < -1# Then offsetFraction = -1#
    offsetFraction = offsetFraction * offsetRoom

    'Cpk that this Cp and offset give; a very capable process that sits near
    'the centre is moved further off centre so its Cpk stays within the band.
    featureCpk = featureCp * (1# - Abs(offsetFraction))

    If featureCpk > requiredCpk + CPK_SPREAD Then
        featureCpk = requiredCpk + CPK_SPREAD
        If offsetFraction < 0 Then
            offsetFraction = -(1# - featureCpk / featureCp)
        Else
            offsetFraction = 1# - featureCpk / featureCp
        End If
    End If

    processMean = (lowerSpec + upperSpec) / 2# + offsetFraction * halfBand

    'Starting sigma from the NEARER spec limit; spreadScale then widens or
    'narrows it until the worst group (machine or machine+fixture) hits the target.
    standardDeviation = MinimumValue( _
        processMean - lowerSpec, _
        upperSpec - processMean) / (3# * featureCpk)

    If standardDeviation <= 0 Then
        standardDeviation = (upperSpec - lowerSpec) / (6# * featureCpk)
    End If

    If gCastMode Then
        groupKind = GROUP_ALL
    ElseIf isDiameter Then
        groupKind = GROUP_MACHINE
    Else
        groupKind = GROUP_STATION
    End If

    groupCount = BuildGroupIds(groupKind, groupIds, numberOfParts)
    spreadScale = 1#

    'Diameters finished by the same tool follow the first one of that tool:
    'same place in the band on every part, within about 1 um.
    If isDiameter And Not gCastMode Then
        diameterTool = DiameterToolKey(featureName, operationIndex)
        If Len(diameterTool) > 0 Then
            toolSlot = DiameterToolIndex(diameterTool)
            If toolSlot > 0 Then
                For partNumber = 1 To numberOfParts
                    ownNoise = TP_TOOL_OWN_NOISE * RandomStandardNormal()
                    If ownNoise > 2# * TP_TOOL_OWN_NOISE Then ownNoise = 2# * TP_TOOL_OWN_NOISE
                    If ownNoise < -2# * TP_TOOL_OWN_NOISE Then ownNoise = -2# * TP_TOOL_OWN_NOISE
                    series(partNumber) = RoundWithinLimits( _
                        lowerSpec + gDiaFraction(partNumber, toolSlot) * (upperSpec - lowerSpec) + ownNoise, _
                        lowerSpec, upperSpec)
                    results(rowIndex, partNumber) = series(partNumber)
                Next partNumber
                observedCpk = GroupMinimumCpk(series, groupIds, numberOfParts, groupCount, _
                                              False, lowerSpec, upperSpec)
                If observedCpk < requiredCpk Then gBelowMinCpk = gBelowMinCpk + 1
                GenerateStandardFeature = True
                Exit Function
            End If
        End If
    End If

    For attempt = 1 To MAX_ROW_TRIES

        FillSeries series, numberOfParts, lowerSpec, upperSpec, _
                   processMean, standardDeviation * spreadScale, isDiameter, False

        For partNumber = 1 To numberOfParts
            series(partNumber) = RoundWithinLimits( _
                series(partNumber), lowerSpec, upperSpec)
        Next partNumber

        'Cpk of the worst group, calculated from the generated parts themselves.
        observedCpk = GroupMinimumCpk(series, groupIds, numberOfParts, groupCount, _
                                      False, lowerSpec, upperSpec)

        cpkGap = CpkBandGap(observedCpk, requiredCpk, CPK_SPREAD)

        If cpkGap < bestGap Then
            bestGap = cpkGap
            bestCpk = observedCpk
            CopySeries series, bestSeries, numberOfParts
        End If

        If cpkGap = 0# Then
            accepted = True
            Exit For
        End If

        spreadScale = NextSpreadScale(spreadScale, observedCpk, featureCpk)

    Next attempt

    If bestCpk < requiredCpk Then gBelowMinCpk = gBelowMinCpk + 1

    For partNumber = 1 To numberOfParts
        results(rowIndex, partNumber) = bestSeries(partNumber)
    Next partNumber

    'First diameter of its finishing tool: keep its place in the band.
    If Len(diameterTool) > 0 Then
        gDiaCount = gDiaCount + 1
        If gDiaCount > UBound(gDiaKeys) Then
            ReDim Preserve gDiaKeys(1 To gDiaCount * 2)
            ReDim Preserve gDiaFraction(1 To numberOfParts, 1 To gDiaCount * 2)
        End If
        gDiaKeys(gDiaCount) = diameterTool
        For partNumber = 1 To numberOfParts
            gDiaFraction(partNumber, gDiaCount) = (bestSeries(partNumber) - lowerSpec) / (upperSpec - lowerSpec)
        Next partNumber
    End If

    GenerateStandardFeature = True

End Function

Private Function GeneratePositionGroup( _
    ByRef axisRows() As Long, _
    ByVal axisCount As Long, _
    ByVal positionRow As Long, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant, _
    ByVal numberOfParts As Long, _
    ByVal minimumCpk As Double, _
    ByVal featureShift As Double, _
    ByVal isConcentricity As Boolean) As Boolean

    Dim axisNominal() As Double
    Dim axisLowerUnused As Double
    Dim axisUpperUnused As Double
    Dim axisHalfTolerance As Double
    Dim smallestAxisHalf As Double

    Dim positionNominal As Double
    Dim positionLower As Double
    Dim positionUpper As Double
    Dim positionTolerance As Double
    Dim axisLimit As Double

    Dim featureCpk As Double
    Dim requiredCpk As Double
    Dim meanDeviation As Double
    Dim standardDeviation As Double

    Dim deviation() As Double
    Dim rawDeviation() As Double
    Dim coordinates() As Double
    Dim bestCoordinates() As Double
    Dim positions() As Double
    Dim bestPositions() As Double
    Dim groupIds() As Long
    Dim groupCount As Long

    Dim squaredSum As Double
    Dim axisDeviation As Double
    Dim observedCpk As Double
    Dim bestCpk As Double
    Dim cpkGap As Double
    Dim bestGap As Double

    Dim axisNumber As Long
    Dim partNumber As Long
    Dim attempt As Long

    GeneratePositionGroup = False

    ReDim axisNominal(1 To axisCount)
    smallestAxisHalf = 1E+30

    For axisNumber = 1 To axisCount

        If Not TryGetFeatureLimits( _
                nominals(axisRows(axisNumber)), _
                uppers(axisRows(axisNumber)), _
                lowers(axisRows(axisNumber)), _
                axisNominal(axisNumber), _
                axisLowerUnused, axisUpperUnused) Then Exit Function

        axisHalfTolerance = MinimumValue( _
            axisUpperUnused - axisNominal(axisNumber), _
            axisNominal(axisNumber) - axisLowerUnused)

        If axisHalfTolerance < smallestAxisHalf Then
            smallestAxisHalf = axisHalfTolerance
        End If

    Next axisNumber

    If Not TryGetFeatureLimits( _
            nominals(positionRow), uppers(positionRow), lowers(positionRow), _
            positionNominal, positionLower, positionUpper) Then Exit Function

    positionTolerance = MaximumValue( _
        Abs(positionUpper - positionNominal), _
        Abs(positionLower - positionNominal))

    If positionTolerance <= 0 Then Exit Function

    ReDim coordinates(1 To axisCount, 1 To numberOfParts)
    ReDim bestCoordinates(1 To axisCount, 1 To numberOfParts)
    ReDim positions(1 To numberOfParts)
    ReDim bestPositions(1 To numberOfParts)

    'The minimum Cpk applies to each machine + fixture.
    groupCount = BuildGroupIds(GROUP_STATION, groupIds, numberOfParts)

    If isConcentricity Then

        'Concentricity axes are built like a TP hole (sources, tool / face /
        'side links); the axes also stay inside their own tolerance.
        requiredCpk = CONC_MIN_CPK

        GenerateTpFromCauses axisNominal, axisCount, positionTolerance, requiredCpk, _
                             groupIds, groupCount, numberOfParts, _
                             bestCoordinates, bestPositions, bestCpk, _
                             positionRow, axisRows, smallestAxisHalf

    Else

        'Tier table applies to the TP tolerance band.
        requiredCpk = RequiredCpkForBand(positionUpper - positionLower, minimumCpk)

        If requiredCpk < minimumCpk Then gLoweredCpk = gLoweredCpk + 1

        GenerateTpFromCauses axisNominal, axisCount, positionTolerance, requiredCpk, _
                             groupIds, groupCount, numberOfParts, _
                             bestCoordinates, bestPositions, bestCpk, _
                             positionRow, axisRows, 1E+30

    End If

    If bestCpk < requiredCpk Then gBelowMinCpk = gBelowMinCpk + 1

    For partNumber = 1 To numberOfParts

        For axisNumber = 1 To axisCount
            results(axisRows(axisNumber), partNumber) = _
                bestCoordinates(axisNumber, partNumber)
        Next axisNumber

        results(positionRow, partNumber) = bestPositions(partNumber)

    Next partNumber

    GeneratePositionGroup = True

End Function

' Standard normal number for one TP source: the tool group's own (shared by
' every hole of the group), or a fresh one when links are off.
Private Function SourceNormal( _
    ByVal useLinks As Boolean, _
    ByVal slot As Long, _
    ByVal groupIndex As Long) As Double

    If useLinks Then
        SourceNormal = gLinkData(slot, groupIndex)
    Else
        SourceNormal = RandomStandardNormal()
    End If

End Function

' Index of a shared TP source key; a new key gets its random numbers:
'   1-36 fixture offsets (12 machine+fixtures x X,Y,Z), 37-54 machine offsets,
'   55-72 wear directions, 73-90 thermal directions (6 machines x X,Y,Z),
'   91-96 tool life and 97-102 tool age at the start (0..1, per machine).
Private Function LinkIndex(ByVal linkKey As String) As Long

    Dim index As Long
    Dim slot As Long

    For index = 1 To gLinkCount
        If gLinkKeys(index) = linkKey Then
            LinkIndex = index
            Exit Function
        End If
    Next index

    gLinkCount = gLinkCount + 1

    If gLinkCount > UBound(gLinkKeys) Then
        ReDim Preserve gLinkKeys(1 To gLinkCount * 2)
        ReDim Preserve gLinkData(1 To LINK_SLOTS, 1 To gLinkCount * 2)
    End If

    gLinkKeys(gLinkCount) = linkKey

    For slot = 1 To 90
        gLinkData(slot, gLinkCount) = RandomStandardNormal()
    Next slot

    For slot = 91 To LINK_SLOTS
        gLinkData(slot, gLinkCount) = Rnd()
    Next slot

    LinkIndex = gLinkCount

End Function

' Index of the shared random numbers of a tool group, per part:
'   1-3 noise (X,Y,Z), 4 outlier chance, 5 outlier size, 6-8 outlier direction.
Private Function HoleNoiseIndex(ByVal holeKey As String, ByVal numberOfParts As Long) As Long

    Dim index As Long
    Dim partNumber As Long
    Dim partBase As Long
    Dim slot As Long

    For index = 1 To gHoleNoiseCount
        If gHoleNoiseKeys(index) = holeKey Then
            HoleNoiseIndex = index
            Exit Function
        End If
    Next index

    gHoleNoiseCount = gHoleNoiseCount + 1

    If gHoleNoiseCount > UBound(gHoleNoiseKeys) Then
        ReDim Preserve gHoleNoiseKeys(1 To gHoleNoiseCount * 2)
        ReDim Preserve gHoleNoise(1 To NOISE_SLOTS * numberOfParts, 1 To gHoleNoiseCount * 2)
        ReDim Preserve gGroupNoiseSigma(1 To gHoleNoiseCount * 2)
        ReDim Preserve gGroupSystematicScale(1 To gHoleNoiseCount * 2)
    End If

    gHoleNoiseKeys(gHoleNoiseCount) = holeKey
    gGroupNoiseSigma(gHoleNoiseCount) = 0#
    gGroupSystematicScale(gHoleNoiseCount) = 0#

    For partNumber = 1 To numberOfParts
        partBase = (partNumber - 1) * NOISE_SLOTS
        For slot = 1 To 3
            gHoleNoise(partBase + slot, gHoleNoiseCount) = RandomStandardNormal()
        Next slot
        gHoleNoise(partBase + 4, gHoleNoiseCount) = Rnd()
        gHoleNoise(partBase + 5, gHoleNoiseCount) = Rnd()
        For slot = 6 To 8
            gHoleNoise(partBase + slot, gHoleNoiseCount) = RandomStandardNormal()
        Next slot
    Next partNumber

    HoleNoiseIndex = gHoleNoiseCount

End Function

' Index of a tool group's sources. A new group mixes its random numbers from
' its face and side (TP_LINK_FACE, TP_LINK_SIDE) and its own.
Private Function GroupLinkIndex( _
    ByVal groupKey As String, _
    ByVal faceIndex As Long, _
    ByVal sideIndex As Long) As Long

    Dim index As Long
    Dim slot As Long
    Dim weightFace As Double
    Dim weightSide As Double

    For index = 1 To gLinkCount
        If gLinkKeys(index) = groupKey Then
            GroupLinkIndex = index
            Exit Function
        End If
    Next index

    index = LinkIndex(groupKey)

    If faceIndex > 0 Then weightFace = TP_LINK_FACE
    If sideIndex > 0 Then weightSide = TP_LINK_SIDE

    For slot = 1 To 90
        gLinkData(slot, index) = Sqr(1# - weightFace - weightSide) * gLinkData(slot, index)
        If faceIndex > 0 Then
            gLinkData(slot, index) = gLinkData(slot, index) + Sqr(weightFace) * gLinkData(slot, faceIndex)
        End If
        If sideIndex > 0 Then
            gLinkData(slot, index) = gLinkData(slot, index) + Sqr(weightSide) * gLinkData(slot, sideIndex)
        End If
    Next slot

    GroupLinkIndex = index

End Function

' Scales a vector to length 1 (left as it is if it is zero).
Private Sub NormaliseVector(ByRef vector() As Double, ByVal axisCount As Long)

    Dim axisNumber As Long
    Dim vectorLength As Double

    For axisNumber = 1 To axisCount
        vectorLength = vectorLength + vector(axisNumber) * vector(axisNumber)
    Next axisNumber

    If vectorLength < 1E-20 Then Exit Sub

    vectorLength = Sqr(vectorLength)

    For axisNumber = 1 To axisCount
        vector(axisNumber) = vector(axisNumber) / vectorLength
    Next axisNumber

End Sub

' "OP30" part of a hole key such as "OP30|2H024".
Private Function OpOfKey(ByVal holeKey As String) As String

    Dim barPosition As Long

    barPosition = InStr(1, holeKey, "|")

    If barPosition > 0 Then
        OpOfKey = Left$(holeKey, barPosition - 1)
    Else
        OpOfKey = holeKey
    End If

End Function

' Finds the hole, face and tools of every TP group (DRF row), and the tightest
' TP tolerance among the groups of the same hole.
Private Sub PrepareTpLinks( _
    ByRef featureNames() As String, _
    ByRef roles() As Long, _
    ByRef opRow() As Long, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByVal numberOfRows As Long, _
    ByVal isTransmission As Boolean)

    Dim ownTolerance() As Double
    Dim upperName As String
    Dim opText As String
    Dim holeId As String
    Dim datumKey As String
    Dim nominal As Double
    Dim lowerSpec As Double
    Dim upperSpec As Double
    Dim i As Long
    Dim j As Long

    ReDim gTpHoleKey(1 To numberOfRows)
    ReDim gTpFaceKey(1 To numberOfRows)
    ReDim gTpSideKey(1 To numberOfRows)
    ReDim gTpToolKeys(1 To numberOfRows)
    ReDim gTpHoleTol(1 To numberOfRows)
    ReDim ownTolerance(1 To numberOfRows)

    For i = 1 To numberOfRows

        If roles(i) = ROLE_TP_VALID Or roles(i) = ROLE_CONC_VALID Then

            upperName = UCase$(featureNames(i))
            opText = OperationText(opRow(i), isTransmission)
            holeId = FirstHoleId(upperName)

            If Len(holeId) > 0 Then
                gTpFaceKey(i) = opText & "|" & FaceOfHole(holeId)
                gTpSideKey(i) = opText & "|" & SideOfHole(holeId)
                gTpToolKeys(i) = ToolsForHole(holeId, opText, isTransmission)
                If Len(gTpToolKeys(i)) > 0 Then
                    'Group = the tool that finishes the hole (last in the op).
                    gTpHoleKey(i) = opText & "|TOOL " & LastListItem(gTpToolKeys(i))
                Else
                    gTpHoleKey(i) = opText & "|" & holeId
                End If
            Else
                datumKey = DatumLetterKey(upperName)
                If Len(datumKey) > 0 Then
                    gTpHoleKey(i) = opText & "|" & datumKey
                ElseIf roles(i) = ROLE_CONC_VALID And Len(SecondLastWord(featureNames(i))) > 0 Then
                    gTpHoleKey(i) = opText & "|GEOMETRY " & UCase$(SecondLastWord(featureNames(i)))
                Else
                    gTpHoleKey(i) = opText & "|ROW " & i
                End If
            End If

            If TryGetFeatureLimits(nominals(i), uppers(i), lowers(i), _
                                   nominal, lowerSpec, upperSpec) Then
                ownTolerance(i) = MaximumValue(Abs(upperSpec - nominal), Abs(lowerSpec - nominal))
            End If

        End If

    Next i

    For i = 1 To numberOfRows
        If Len(gTpHoleKey(i)) > 0 Then
            gTpHoleTol(i) = ownTolerance(i)
            For j = 1 To numberOfRows
                If gTpHoleKey(j) = gTpHoleKey(i) And ownTolerance(j) > 0 Then
                    If gTpHoleTol(i) <= 0 Or ownTolerance(j) < gTpHoleTol(i) Then
                        gTpHoleTol(i) = ownTolerance(j)
                    End If
                End If
            Next j
        End If
    Next i

End Sub

' Finishing tool of a diameter ("op|tool"), or "" if its hole is not in ToolTable.
Private Function DiameterToolKey(ByVal featureName As String, ByVal operationIndex As Long) As String

    Dim holeId As String
    Dim opText As String
    Dim tools As String

    holeId = FirstHoleId(UCase$(featureName))
    If Len(holeId) = 0 Then Exit Function

    opText = OperationText(operationIndex, gIsTransmission)
    tools = ToolsForHole(holeId, opText, gIsTransmission)
    If Len(tools) = 0 Then Exit Function

    DiameterToolKey = opText & "|" & LastListItem(tools)

End Function

' Index of a finishing tool already used by a diameter (0 if none yet).
Private Function DiameterToolIndex(ByVal toolKey As String) As Long

    Dim index As Long

    For index = 1 To gDiaCount
        If gDiaKeys(index) = toolKey Then
            DiameterToolIndex = index
            Exit Function
        End If
    Next index

End Function

' True for a plane, distance or face position row (see PLANE_NAME_WORDS).
Private Function IsPlaneRow( _
    ByVal featureName As String, _
    ByVal lastWordText As String, _
    ByVal nominalValue As Variant, _
    ByVal upperTolerance As Variant, _
    ByVal lowerTolerance As Variant) As Boolean

    Dim upperName As String
    Dim nominal As Double
    Dim lowerSpec As Double
    Dim upperSpec As Double

    upperName = UCase$(featureName)

    If Not NameHasPiece(upperName, PLANE_NAME_WORDS) Then Exit Function
    If NameHasPiece(upperName, DEPTH_NAME_WORDS) Then Exit Function
    If IsDiameterWord(lastWordText) Then Exit Function
    If IsCastFeature(featureName) Then Exit Function
    If IsZeroWidthTolerance(nominalValue, upperTolerance, lowerTolerance) Then Exit Function
    If Not TryGetFeatureLimits(nominalValue, upperTolerance, lowerTolerance, _
                               nominal, lowerSpec, upperSpec) Then Exit Function

    'Form rows (flatness, parallelism, ...): nominal 0 and lower limit 0.
    If NumbersAreEqual(nominal, 0#) And NumbersAreEqual(lowerSpec, 0#) Then Exit Function

    IsPlaneRow = True

End Function

' Last item of a comma-separated list.
Private Function LastListItem(ByVal listText As String) As String

    Dim items() As String

    items = Split(listText, ",")
    LastListItem = items(UBound(items))

End Function

' First hole/face ID in a name ("" if none).
Private Function FirstHoleId(ByVal upperName As String) As String

    Dim position As Long
    Dim holeId As String
    Dim idLength As Long

    For position = 1 To Len(upperName)
        If TryReadHoleId(upperName, position, holeId, idLength) Then
            FirstHoleId = holeId
            Exit Function
        End If
    Next position

End Function

' Face of a hole: the number in front of the H or F (2H021 -> face 2).
' Checked against the hole charts: every TP hole sits on that face.
Private Function FaceOfHole(ByVal holeId As String) As String

    FaceOfHole = "FACE " & Left$(holeId, FaceDigits(holeId))

End Function

' Side of a face, as the hole charts name it: the face, a point, then the
' hole number without its last two digits (1H1321 -> side 1.13,
' 2H021 -> side 2.0). Checked against the hole charts for every TP hole.
Private Function SideOfHole(ByVal holeId As String) As String

    Dim faceLength As Long
    Dim numberPart As String

    faceLength = FaceDigits(holeId)
    numberPart = Mid$(holeId, faceLength + 2)

    If Len(numberPart) < 3 Then Exit Function

    SideOfHole = "SIDE " & Left$(holeId, faceLength) & "." & _
                 Left$(numberPart, Len(numberPart) - 2)

End Function

' Number of digits in front of the H or F of a hole ID.
Private Function FaceDigits(ByVal holeId As String) As Long

    Dim position As Long

    position = 1

    Do While position <= Len(holeId)
        If Mid$(holeId, position, 1) < "0" Or Mid$(holeId, position, 1) > "9" Then Exit Do
        position = position + 1
    Loop

    FaceDigits = position - 1

End Function

' "DATUM W" for names such as DATUM_W_TP or DAT_W_CIR ("" if none).
Private Function DatumLetterKey(ByVal upperName As String) As String

    Dim position As Long
    Dim letters As String
    Dim ch As String

    position = InStr(1, upperName, "DATUM_")
    If position > 0 Then
        position = position + 6
    Else
        position = InStr(1, upperName, "DAT_")
        If position > 0 Then position = position + 4
    End If

    If position = 0 Then Exit Function

    Do While position <= Len(upperName)
        ch = Mid$(upperName, position, 1)
        If ch < "A" Or ch > "Z" Then Exit Do
        letters = letters & ch
        position = position + 1
    Loop

    If Len(letters) > 0 Then DatumLetterKey = "DATUM " & letters

End Function

' Tools of one hole in one op, comma separated ("" if the hole is not listed).
Private Function ToolsForHole( _
    ByVal holeId As String, _
    ByVal opText As String, _
    ByVal isTransmission As Boolean) As String

    Dim table As String
    Dim startPosition As Long
    Dim endPosition As Long
    Dim entries() As String
    Dim k As Long
    Dim tools As String

    table = ToolTable(isTransmission)
    startPosition = InStr(1, table, ";" & holeId & "=", vbBinaryCompare)
    If startPosition = 0 Then Exit Function

    startPosition = startPosition + Len(holeId) + 2
    endPosition = InStr(startPosition, table, ";")
    entries = Split(Mid$(table, startPosition, endPosition - startPosition), ",")

    For k = LBound(entries) To UBound(entries)
        If Left$(entries(k), Len(opText) + 1) = opText & ":" Then
            If Len(tools) > 0 Then tools = tools & ","
            tools = tools & Mid$(entries(k), Len(opText) + 2)
        End If
    Next k

    ToolsForHole = tools

End Function

' Hole -> tools table from the CNC tool lists (hole=OP:tool,OP:tool;...).
' Used to link holes cut by the same tool in the same op.
Private Function ToolTable(ByVal isTransmission As Boolean) As String

    Dim t As String

    t = ";"

    If isTransmission Then
    t = t & "1H551=OP30:T3070,OP30:T3005;1H341=OP30:T3070,OP30:T3005;1H801=OP30:T3008_T,OP30:T3009_T,OP30:T2042_T;1H921=OP10:T1029_T,OP10:T1032_T;"
    t = t & "1H010=OP30:T3018_T,OP30:T3027_T,OP30:T3045_T;1H400=OP10:T2018_T,OP30:T3021_T;1H420=OP30:T3055_T;1H403=OP30:T1026_T,OP30:T3006_T;"
    t = t & "1H425=OP30:T1026_T,OP30:T3006_T;1H701=OP30:T3014_T,OP30:T3016_T;1H621=OP10:T1028_T,OP30:T3011_T;1H611=OP10:T1030_T,OP30:T3011_T;"
    t = t & "1H110=OP10:T1030_T,OP30:T3011_T;1H105=OP30:T3007_T,OP30:T3011_T;1H1072=OP30:T2048_T,OP30:T3016_T;1H1061=OP30:T3008_T,OP30:T3009_T,OP30:T3011_T;"
    t = t & "1H002=OP10:T1030_T,OP30:T3011_T;1H1062=OP30:T1026_T,OP30:T3006_T;1H322=OP30:T3031_TS;1H115=OP10:T1011_T,OP10:T1012_T;"
    t = t & "1H321=OP30:T1025_T,OP30:T3006_T;1H003=OP30:T3055_T;1H1081=OP30:T3008_T,OP30:T3009_T,OP30:T3011_T;1H415=OP30:T1025_T,OP30:T3006_T;"
    t = t & "1H1011=OP10:T1022_T,OP10:T1023_T;12H101=OP10:T1010_T;1H1041=OP10:T1037_T,OP10:T1023_T;2H024=OP30:T2010_T,OP30:T3022_T;"
    t = t & "2H030=OP30:T2012_T,OP30:T3024_T;2H500=OP20:T2011_T,OP30:T3023_T;2H040=OP30:T2017_T;2H122=OP30:T3013_T,OP30:T3038_T,OP30:T3016_T;"
    t = t & "2H119=OP30:T2048_T,OP30:T3016_T;2H115=OP30:T2048_T,OP30:T3015_T,OP30:T3016_T;2H103=OP30:T2048_T,OP30:T3016_T;2H102=OP20:T2050_T,OP30:T3016_T;"
    t = t & "2H117=OP30:T2048_T,OP30:T3016_T;2H703=OP30:T2058_T;2H700=OP20:T2013_T,OP30:T3028_T;2H800=OP20:T2021_T,OP30:T3043_T;"
    t = t & "2H921=OP30:T2060_T,OP30:T2061_T,OP30:T2062_T,OP30:T2042_T;22H115=OP20:T2037_T;22H101=OP20:T2016_T;22H111=OP20:T2015_T;"
    t = t & "2H405=OP20:T2027_T,OP30:T3056_T;2H410=OP30:T3017_T;2H1101=OP30:T2048_T,OP30:T3016_T;2H301=OP20:T2045_T,OP30:T3006_T;"
    t = t & "2H140=OP30:T3060_T,OP30:T2052_T;31H110=OP10:T1041_T;31H111=OP10:T1028_T,OP10:T1032_T;3H101=OP10:T1037_T,OP10:T1023_T;"
    t = t & "32H108=OP20:T1029_T,OP20:T2043_T;32H113=OP20:T1029_T,OP20:T2043_T;33H110=OP30:T3008_T,OP30:T3009_T,OP30:T3011_T;33H109=OP30:T3010_T,OP30:T3011_T;"
    t = t & "33H202=OP30:T3010_T,OP30:T3009_T,OP30:T3040_T,OP30:T3011_T;33H012=OP10:T1007_T,OP10:T1016_T;33H220=OP30:T3039_T;33H210=OP30:T3040_T;"
    t = t & "33H005=OP20:T2069_T,OP20:T2047_T;33H001=OP10:T1034_T;4H112=OP20:T2066_T;4H211=OP20:T2053_T,OP20:T2056_T;"
    t = t & "4H221=OP20:T2054_T,OP20:T2056_T;4H500=OP20:T2035_T;4H001=OP20:T2059_T,OP20:T2052_T;4H401=OP10:T1030_T,OP20:T2043_T;"
    t = t & "4H300=OP10:T1041_T;4H301=OP10:T1028_T,OP10:T1032_T;51H100=OP20:T2025_T,OP20:T2026_T;51H101=OP10:T1028_T,OP20:T2043_T;"
    t = t & "51H111=OP20:T2045_T,OP20:T2047_T;51H102=OP20:T2034_T;51H200=OP20:T2025_T,OP20:T2026_T;51H210=OP10:T1010_T;"
    t = t & "53H001=OP20:T2049_T,OP20:T2052_T;6H603=OP20:T2045_T,OP20:T2047_T;6H625=OP20:T2046_T,OP20:T2047_T;6H003=OP10:T1030_T,OP10:T1032_T;"
    t = t & "6H002=OP10:T1030_T,OP10:T1032_T;6H301=OP10:T1029_T,OP10:T1032_T;6H001=OP10:T1029_T,OP20:T2043_T;6H203=OP10:T1039_T,OP10:T1027_T;"
    t = t & "6H503=OP10:T1024_T;6H411=OP10:T1028_T,OP10:T1032_T;6H021=OP10:T1013_T,OP10:T1015_T;6H012=OP20:T1025_T,OP20:T2047_T;"
    t = t & "1H410=OP30:T3020_T;1H200=OP10:T1002_T,OP30:T3042_T;2H010=OP20:T2070_T,OP20:T2102_T,OP30:T3032_T,OP30:T3054_T;2H200=OP10:T1040_T,OP30:T3020_T,OP30:T3029_T;"
    t = t & "6H600=OP10:T2018_T,OP20:T2019_T;6H030=OP10:T1034_T,OP10:T1035_T,OP10:T1040_T;1H800=OP30:T3019_T;1H004=OP10:T1036_T;"
    t = t & "1H900=OP20:T2015_T,OP30:T3043_T;10H120=OP10:T1007_T,OP10:T1016_T,OP10:T1017_T;13H101=OP10:T1007_T,OP10:T1019_T;10H125=OP10:T1007_T,OP10:T1020_T,OP10:T1021_T;"
    t = t & "11H410=OP30:T3031_TS;1H421=OP30:T3030_T;1H422=OP30:T3030_T;22H116=OP20:T2037_T;"
    t = t & "22H010=OP20:T2030_T;6H050=OP10:T1035_T;6H040=OP10:T1035_T;6H621=OP10:T1020_T,OP10:T1021_T;"
    t = t & "6H611=OP10:T1020_T;33H011=OP30:T2039_T;"
    Else
    t = t & "1H121=OP20:T1061_CS,OP20:T2036_C;1H101=OP20:T1061_CS;1H211=OP10:T1021_C;1H221=OP10:T1021_C;"
    t = t & "1H130=OP10:T1045_C,OP10:T1065_C,OP20:T2039_C;1H321=OP20:T2030_C,OP20:T2052_C;1H010=OP10:T1041_C,OP10:T1042_C;11H001=OP10:T1041_C,OP10:T1042_C;"
    t = t & "13H001=OP10:T1040_C,OP10:T1044_C;15H001=OP10:T1040_C,OP10:T1047_C,OP10:T1048_C;1H020=OP10:T1023_C,OP20:T2032_C;1H030=OP10:T1023_C,OP20:T2032_C;"
    t = t & "1H031=OP10:T1023_C,OP20:T2032_C;1H012=OP10:T1041_C,OP10:T1042_C;1H050=OP20:T2053_C,OP20:T2050_C;12H001=OP10:T1040_C,OP10:T1044_C;"
    t = t & "1H013=OP20:T1015_C,OP20:T1016_C;1H040=OP10:T1024_C,OP20:T2003_C,OP20:T2038_C;1H011=OP10:T1047_C,OP10:T1048_C;1H421=OP20:T1015_C,OP20:T1016_C;"
    t = t & "1H420=OP20:T1031_C,OP20:T2005_C,OP20:T2029_C;1H410=OP20:T1031_C,OP20:T2005_C,OP20:T2029_C;1H411=OP20:T1066_C,OP20:T1016_C;1H415=OP20:T2053_C;"
    t = t & "1H700=OP10:T1008_C,OP20:T2025_C;1H500=OP20:T1033_C,OP20:T2040_C;1H601=OP20:T1039_C;1H600=OP10:T1025_C,OP10:T1030_C,OP20:T2102_C,OP20:T2059_C;"
    t = t & "1H1001=OP20:T1017_C,OP20:T1018_C;1H901=OP20:T2101_C,OP20:T2019_C;1H931=OP20:T2061_C,OP20:T2062_C,OP20:T2063_C,OP20:T2064_C;1H1101=OP20:T1036_C,OP20:T1037_C,OP20:T2034_C;"
    t = t & "1H1111=OP20:T1036_C,OP20:T1037_C,OP20:T2034_C;1H1121=OP20:T1036_C,OP20:T1037_C,OP20:T2034_C;1H1131=OP20:T1036_C,OP20:T1037_C,OP20:T2034_C;1H1321=OP20:T2017_C,OP20:T2019_C,OP20:T2103_C;"
    t = t & "1H1311=OP20:T2017_C,OP20:T2019_C,OP20:T2035_C;1H1331=OP20:T2017_C,OP20:T2019_C;1H1021=OP10:T1008_C,OP20:T1061_CS,OP20:T2033_C;1H1721=OP20:T1064_C,OP20:T2019_C;"
    t = t & "2H130=OP20:T2014_C,OP20:T1018_C;2H131=OP20:T2014_C,OP20:T1018_C;2H120=OP20:T2009_C,OP20:T2043_C;2H201=OP20:T2011_C,OP20:T2013_C;"
    t = t & "2H115=OP20:T2011_C,OP20:T2013_C;2H116=OP20:T2018_C;2H110=OP20:T2011_C,OP20:T2013_C,OP20:T2043_C;2H101=OP20:T2018_C;"
    t = t & "2H105=OP20:T2009_C,OP20:T2018_C,OP20:T2043_C;2H401=OP20:T2016_C,OP20:T2019_C;2H601=OP20:T2020_C,OP20:T2045_C;2H118=OP20:T2017_C,OP20:T2019_C;"
    t = t & "2H410=OP20:T2051_C,OP20:T2056_C;3H201=OP10:T1011_C,OP10:T1014_C,OP10:T1047_C,OP10:T1048_C;3H101=OP20:T2018_C,OP20:T2036_C;33H010=OP10:T1045_C,OP10:T1065_C;"
    t = t & "33H011=OP10:T1045_C,OP10:T1065_C;32H010=OP10:T1041_C,OP10:T1042_C;32H011=OP10:T1041_C,OP10:T1042_C;35H101=OP10:T1051_C,OP10:T1052_C;"
    t = t & "36H101=OP10:T1040_C,OP10:T1045_C,OP10:T1065_C;37H101=OP10:T1040_C,OP10:T1045_C,OP10:T1065_C;4H101=OP10:T1045_C,OP10:T1053_C;52H110=OP10:T1019_C,OP10:T1020_C;"
    t = t & "51H111=OP10:T1025_C,OP10:T1030_C;6H110=OP10:T1025_C,OP10:T1030_C;6H120=OP10:T1035_C;1H000=OP10:T1032_C,OP20:T2025_C,OP20:T2044_C,OP20:T2005_C;"
    t = t & "1H300=OP10:T1004_C,OP20:T2007_C,OP20:T2038_C,OP20:T2044_C;1H800=OP10:T1032_C,OP20:T2027_C;1H921=OP10:T1029_C,OP10:T1030_C;31H010=OP10:T1045_C,OP10:T1065_C,OP10:T1046_C;"
    End If

    ToolTable = t

End Function

' Hole position measured as axes only (no DRF): built like a TP hole from
' fixture, machine, tool wear, heat and part-to-part noise, each a share of
' the axis's half tolerance, with the same tool / face / side links. The
' minimum Cpk applies to every axis, per machine + fixture.
Private Function GenerateAxisOnlyGroup( _
    ByRef axisRows() As Long, _
    ByVal axisCount As Long, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant, _
    ByVal numberOfParts As Long, _
    ByVal minimumCpk As Double, _
    ByVal operationIndex As Long) As Boolean

    Dim nominal(1 To MAX_TP_AXES) As Double
    Dim lowerSpec(1 To MAX_TP_AXES) As Double
    Dim upperSpec(1 To MAX_TP_AXES) As Double
    Dim centre(1 To MAX_TP_AXES) As Double
    Dim halfBand(1 To MAX_TP_AXES) As Double
    Dim letter(1 To MAX_TP_AXES) As Long
    Dim direction(1 To MAX_TP_AXES) As Double
    Dim noiseSigma(1 To MAX_TP_AXES) As Double
    Dim smallestBand As Double
    Dim requiredCpk As Double
    Dim featureCpk As Double
    Dim groupIds() As Long
    Dim groupCount As Long
    Dim useLinks As Boolean
    Dim upperName As String
    Dim opText As String
    Dim holeId As String
    Dim holeKey As String
    Dim tools As String
    Dim faceIndex As Long
    Dim sideIndex As Long
    Dim linkIndexValue As Long
    Dim stationOffset() As Double
    Dim machineOffset() As Double
    Dim wearDirection() As Double
    Dim thermalDirection() As Double
    Dim wearLevel() As Double
    Dim systematic() As Double
    Dim stationSum() As Double
    Dim stationCountParts() As Long
    Dim series() As Double
    Dim values() As Double
    Dim bestValues() As Double
    Dim sourceScale As Double
    Dim thermalNow As Double
    Dim highestFraction As Double
    Dim fraction As Double
    Dim noiseScale As Double
    Dim systematicScale As Double
    Dim kickSize As Double
    Dim isOutlier As Boolean
    Dim observedCpk As Double
    Dim axisCpk As Double
    Dim bestCpk As Double
    Dim cpkGap As Double
    Dim bestGap As Double
    Dim toolLife As Long
    Dim toolAge As Long
    Dim axisNumber As Long
    Dim partNumber As Long
    Dim stationNumber As Long
    Dim machineNumber As Long
    Dim dayNumber As Long
    Dim attempt As Long

    GenerateAxisOnlyGroup = False
    smallestBand = 1E+30

    For axisNumber = 1 To axisCount
        If Not TryGetFeatureLimits(nominals(axisRows(axisNumber)), uppers(axisRows(axisNumber)), _
                                   lowers(axisRows(axisNumber)), nominal(axisNumber), _
                                   lowerSpec(axisNumber), upperSpec(axisNumber)) Then Exit Function
        centre(axisNumber) = (lowerSpec(axisNumber) + upperSpec(axisNumber)) / 2#
        halfBand(axisNumber) = (upperSpec(axisNumber) - lowerSpec(axisNumber)) / 2#
        If halfBand(axisNumber) <= 0 Then Exit Function
        If 2# * halfBand(axisNumber) < smallestBand Then smallestBand = 2# * halfBand(axisNumber)
        letter(axisNumber) = InStr(1, "XYZ", LastWord(gRowNames(axisRows(axisNumber))), vbTextCompare)
        If letter(axisNumber) = 0 Then letter(axisNumber) = axisNumber
    Next axisNumber

    requiredCpk = RequiredCpkForBand(smallestBand, minimumCpk)
    If requiredCpk < minimumCpk Then gLoweredCpk = gLoweredCpk + 1
    featureCpk = requiredCpk + TP_TARGET_SPREAD * Rnd()

    groupCount = BuildGroupIds(GROUP_STATION, groupIds, numberOfParts)
    useLinks = (gMachineCount <= LINK_MAX_MACHINES)
    sourceScale = TP_SOURCE_SCALE / Sqr(2#)

    '--- Links: finishing tool, face and side, as for TP holes ----------
    upperName = UCase$(gRowNames(axisRows(1)))
    opText = OperationText(operationIndex, gIsTransmission)
    holeId = FirstHoleId(upperName)

    If Len(holeId) > 0 Then
        faceIndex = LinkIndex("F|" & opText & "|" & FaceOfHole(holeId))
        If Len(SideOfHole(holeId)) > 0 Then sideIndex = LinkIndex("S|" & opText & "|" & SideOfHole(holeId))
        tools = ToolsForHole(holeId, opText, gIsTransmission)
        If Len(tools) > 0 Then
            holeKey = opText & "|TOOL " & LastListItem(tools)
        Else
            holeKey = opText & "|" & holeId
        End If
    ElseIf Len(DatumLetterKey(upperName)) > 0 Then
        holeKey = opText & "|" & DatumLetterKey(upperName)
    Else
        holeKey = opText & "|GEOMETRY " & SecondLastWord(upperName)
    End If

    linkIndexValue = GroupLinkIndex("G|" & holeKey, faceIndex, sideIndex)

    '--- Fixed sources (fractions of each axis's half tolerance) ---------
    ReDim stationOffset(1 To gStationCount, 1 To axisCount)
    ReDim machineOffset(1 To gMachineCount, 1 To axisCount)
    ReDim wearDirection(1 To gMachineCount, 1 To axisCount)
    ReDim thermalDirection(1 To gMachineCount, 1 To axisCount)
    ReDim wearLevel(1 To gMachineCount, 0 To gTotalDays - 1)

    For stationNumber = 1 To gStationCount
        For axisNumber = 1 To axisCount
            stationOffset(stationNumber, axisNumber) = TP_SHARE_FIXTURE * sourceScale * _
                SourceNormal(useLinks, (stationNumber - 1) * 3 + letter(axisNumber), linkIndexValue)
        Next axisNumber
    Next stationNumber

    For machineNumber = 1 To gMachineCount

        For axisNumber = 1 To axisCount
            machineOffset(machineNumber, axisNumber) = TP_SHARE_MACHINE * sourceScale * _
                SourceNormal(useLinks, 36 + (machineNumber - 1) * 3 + letter(axisNumber), linkIndexValue)
            direction(axisNumber) = SourceNormal(useLinks, 54 + (machineNumber - 1) * 3 + letter(axisNumber), linkIndexValue)
        Next axisNumber
        NormaliseVector direction, axisCount
        For axisNumber = 1 To axisCount
            wearDirection(machineNumber, axisNumber) = direction(axisNumber)
        Next axisNumber

        For axisNumber = 1 To axisCount
            direction(axisNumber) = SourceNormal(useLinks, 72 + (machineNumber - 1) * 3 + letter(axisNumber), linkIndexValue)
        Next axisNumber
        NormaliseVector direction, axisCount
        For axisNumber = 1 To axisCount
            thermalDirection(machineNumber, axisNumber) = direction(axisNumber)
        Next axisNumber

        If useLinks Then
            toolLife = TP_TOOL_LIFE_MIN + Int(gLinkData(90 + machineNumber, linkIndexValue) * _
                                              (TP_TOOL_LIFE_MAX - TP_TOOL_LIFE_MIN + 1))
            toolAge = Int(gLinkData(96 + machineNumber, linkIndexValue) * toolLife)
        Else
            toolLife = RandBetween(TP_TOOL_LIFE_MIN, TP_TOOL_LIFE_MAX)
            toolAge = RandBetween(0, toolLife - 1)
        End If

        For dayNumber = 0 To gTotalDays - 1
            If toolAge >= toolLife Then toolAge = 0
            wearLevel(machineNumber, dayNumber) = TP_SHARE_DRIFT * TP_WEAR_PART * toolAge / toolLife
            toolAge = toolAge + 1
        Next dayNumber

    Next machineNumber

    ReDim systematic(1 To axisCount, 1 To numberOfParts)
    ReDim stationSum(1 To gStationCount, 1 To axisCount)
    ReDim stationCountParts(1 To gStationCount)

    For partNumber = 1 To numberOfParts
        machineNumber = gMachine(partNumber)
        stationNumber = gStation(partNumber)
        thermalNow = TP_SHARE_DRIFT * (1# - TP_WEAR_PART) * _
            Cos(2# * PI_VALUE * (gHourOfDay(partNumber) - TEMP_PEAK_HOUR) / 24#)
        For axisNumber = 1 To axisCount
            'Fraction of the half tolerance, converted to mm below.
            systematic(axisNumber, partNumber) = halfBand(axisNumber) * ( _
                stationOffset(stationNumber, axisNumber) + _
                machineOffset(machineNumber, axisNumber) + _
                wearLevel(machineNumber, gDayIndex(partNumber)) * wearDirection(machineNumber, axisNumber) + _
                thermalNow * thermalDirection(machineNumber, axisNumber))
            stationSum(stationNumber, axisNumber) = stationSum(stationNumber, axisNumber) + _
                systematic(axisNumber, partNumber)
        Next axisNumber
        stationCountParts(stationNumber) = stationCountParts(stationNumber) + 1
    Next partNumber

    'Largest machine + fixture average, as a fraction of the half tolerance.
    For stationNumber = 1 To gStationCount
        If stationCountParts(stationNumber) > 0 Then
            For axisNumber = 1 To axisCount
                fraction = Abs(stationSum(stationNumber, axisNumber) / stationCountParts(stationNumber)) / _
                           halfBand(axisNumber)
                If fraction > highestFraction Then highestFraction = fraction
            Next axisNumber
        End If
    Next stationNumber

    '--- Noise sized so the worst machine + fixture meets the Cpk ---------
    ReDim series(1 To numberOfParts)
    ReDim values(1 To axisCount, 1 To numberOfParts)
    ReDim bestValues(1 To axisCount, 1 To numberOfParts)
    noiseScale = 1#
    systematicScale = 1#
    bestGap = 1E+30

    For attempt = 1 To MAX_ROW_TRIES

        For axisNumber = 1 To axisCount
            noiseSigma(axisNumber) = MaximumValue( _
                noiseScale * halfBand(axisNumber) * MaximumValue(1# - highestFraction, 0.1) / (3# * featureCpk), _
                TP_MIN_NOISE * halfBand(axisNumber))
        Next axisNumber

        For partNumber = 1 To numberOfParts

            isOutlier = (Rnd() < TP_OUTLIER_PROBABILITY)
            If isOutlier Then kickSize = TP_OUTLIER_MIN + (TP_OUTLIER_MAX - TP_OUTLIER_MIN) * Rnd()

            For axisNumber = 1 To axisCount
                values(axisNumber, partNumber) = centre(axisNumber) + _
                    systematicScale * systematic(axisNumber, partNumber) + _
                    noiseSigma(axisNumber) * RandomStandardNormal()
                If isOutlier Then
                    values(axisNumber, partNumber) = values(axisNumber, partNumber) + _
                        kickSize * noiseSigma(axisNumber) * RandomStandardNormal() / Sqr(2#)
                End If
                values(axisNumber, partNumber) = RoundWithinLimits( _
                    values(axisNumber, partNumber), lowerSpec(axisNumber), upperSpec(axisNumber))
            Next axisNumber

        Next partNumber

        'Worst axis of the worst machine + fixture.
        observedCpk = 1E+30
        For axisNumber = 1 To axisCount
            For partNumber = 1 To numberOfParts
                series(partNumber) = values(axisNumber, partNumber)
            Next partNumber
            axisCpk = GroupMinimumCpk(series, groupIds, numberOfParts, groupCount, False, _
                                      lowerSpec(axisNumber), upperSpec(axisNumber))
            If axisCpk < observedCpk Then observedCpk = axisCpk
        Next axisNumber

        cpkGap = CpkBandGap(observedCpk, requiredCpk, TP_CPK_BAND)

        If cpkGap < bestGap Then
            bestGap = cpkGap
            bestCpk = observedCpk
            For axisNumber = 1 To axisCount
                For partNumber = 1 To numberOfParts
                    bestValues(axisNumber, partNumber) = values(axisNumber, partNumber)
                Next partNumber
            Next axisNumber
        End If

        If cpkGap = 0# Then Exit For

        If observedCpk < requiredCpk And noiseSigma(1) <= TP_MIN_NOISE * halfBand(1) * 1.0001 Then
            systematicScale = systematicScale * 0.9
        Else
            noiseScale = NextSpreadScale(noiseScale, observedCpk, featureCpk)
        End If

    Next attempt

    If bestCpk < requiredCpk Then gBelowMinCpk = gBelowMinCpk + 1

    For axisNumber = 1 To axisCount
        For partNumber = 1 To numberOfParts
            results(axisRows(axisNumber), partNumber) = bestValues(axisNumber, partNumber)
        Next partNumber
    Next axisNumber

    GenerateAxisOnlyGroup = True

End Function

' TP (rounded) of every part from its axis coordinates; never above the tolerance.
Private Sub CalculatePositions( _
    ByRef coordinates() As Double, _
    ByRef axisNominal() As Double, _
    ByRef positions() As Double, _
    ByVal axisCount As Long, _
    ByVal numberOfParts As Long, _
    ByVal positionTolerance As Double)

    Dim partNumber As Long
    Dim axisNumber As Long
    Dim squaredSum As Double
    Dim axisDeviation As Double

    For partNumber = 1 To numberOfParts

        squaredSum = 0#

        For axisNumber = 1 To axisCount
            axisDeviation = coordinates(axisNumber, partNumber) - axisNominal(axisNumber)
            squaredSum = squaredSum + axisDeviation * axisDeviation
        Next axisNumber

        positions(partNumber) = Round(POSITION_MULTIPLIER * Sqr(squaredSum), OUTPUT_DECIMALS)

        If positions(partNumber) > positionTolerance Then
            positions(partNumber) = positionTolerance
        End If

    Next partNumber

End Sub

' TP group built from physical error sources (see TP_SHARE_ constants):
'   axis deviation = fixture offset (per machine+fixture) + machine offset
'                    + tool wear (per machine, builds up, resets at a tool change)
'                    + thermal growth (per machine, through the day)
'                    + part-to-part noise (+ rare outliers).
' The noise is sized so the worst machine+fixture meets the Cpk target; if the
' fixed sources alone are too large, they are scaled back. Returns the best
' coordinates, TP values and their worst-group Cpk.
Private Sub GenerateTpFromCauses( _
    ByRef axisNominal() As Double, _
    ByVal axisCount As Long, _
    ByVal positionTolerance As Double, _
    ByVal requiredCpk As Double, _
    ByRef groupIds() As Long, _
    ByVal groupCount As Long, _
    ByVal numberOfParts As Long, _
    ByRef bestCoordinates() As Double, _
    ByRef bestPositions() As Double, _
    ByRef bestCpk As Double, _
    ByVal positionRow As Long, _
    ByRef axisRows() As Long, _
    ByVal axisHalfLimit As Double)

    Dim radiusBudget As Double
    Dim radialCap As Double
    Dim linkTolerance As Double
    Dim bandWidth As Double
    Dim letter(1 To MAX_TP_AXES) As Long
    Dim holeIndex As Long
    Dim faceIndex As Long
    Dim sideIndex As Long
    Dim ownNoise As Double
    Dim bestNoiseSigma As Double
    Dim bestSystematicScale As Double
    Dim noiseIndex As Long
    Dim lifeIndex As Long
    Dim sourceScale As Double
    Dim useLinks As Boolean
    Dim k As Long
    Dim featureCpk As Double
    Dim direction(1 To MAX_TP_AXES) As Double
    Dim stationOffset() As Double
    Dim machineOffset() As Double
    Dim wearDirection() As Double
    Dim thermalDirection() As Double
    Dim wearLevel() As Double
    Dim systematic() As Double
    Dim coordinates() As Double
    Dim positions() As Double
    Dim stationSum() As Double
    Dim stationCountParts() As Long

    Dim stationNumber As Long
    Dim machineNumber As Long
    Dim dayNumber As Long
    Dim partNumber As Long
    Dim axisNumber As Long
    Dim attempt As Long
    Dim toolLife As Long
    Dim toolAge As Long

    Dim magnitude As Double
    Dim thermalAmplitude As Double
    Dim thermalNow As Double
    Dim highestLevel As Double
    Dim stationLevel As Double
    Dim squaredSum As Double
    Dim radialValue As Double
    Dim baseNoise As Double
    Dim noiseScale As Double
    Dim systematicScale As Double
    Dim noiseSigma As Double
    Dim kickSize As Double
    Dim observedCpk As Double
    Dim cpkGap As Double
    Dim bestGap As Double

    '--- Links to related holes ---------------------------------------
    linkTolerance = positionTolerance
    If gTpHoleTol(positionRow) > 0 And gTpHoleTol(positionRow) < positionTolerance Then
        linkTolerance = gTpHoleTol(positionRow)
    End If

    'A looser feature of a tighter hole follows that hole; any Cpk above the
    'minimum is accepted for it.
    If linkTolerance < positionTolerance * 0.9999 Then
        bandWidth = 1E+30
    Else
        bandWidth = TP_CPK_BAND
    End If

    radiusBudget = linkTolerance / POSITION_MULTIPLIER
    featureCpk = requiredCpk + TP_TARGET_SPREAD * Rnd()
    sourceScale = TP_SOURCE_SCALE / Sqr(2#)

    For axisNumber = 1 To axisCount
        letter(axisNumber) = InStr(1, "XYZ", LastWord(gRowNames(axisRows(axisNumber))), vbTextCompare)
        If letter(axisNumber) = 0 Then letter(axisNumber) = axisNumber
    Next axisNumber

    useLinks = (gMachineCount <= LINK_MAX_MACHINES)

    If Len(gTpFaceKey(positionRow)) > 0 Then faceIndex = LinkIndex("F|" & gTpFaceKey(positionRow))
    If Len(gTpSideKey(positionRow)) > 0 Then sideIndex = LinkIndex("S|" & gTpSideKey(positionRow))
    holeIndex = GroupLinkIndex("G|" & gTpHoleKey(positionRow), faceIndex, sideIndex)

    noiseIndex = HoleNoiseIndex(gTpHoleKey(positionRow), numberOfParts)

    'Tool-change days follow the group's tool.
    lifeIndex = holeIndex

    'A later hole of the group reuses the first hole's noise and scale, and
    'accepts any Cpk above the minimum.
    If gGroupNoiseSigma(noiseIndex) > 0 Then bandWidth = 1E+30

    '--- Fixed sources -------------------------------------------------
    ReDim stationOffset(1 To gStationCount, 1 To axisCount)
    ReDim machineOffset(1 To gMachineCount, 1 To axisCount)
    ReDim wearDirection(1 To gMachineCount, 1 To axisCount)
    ReDim thermalDirection(1 To gMachineCount, 1 To axisCount)
    ReDim wearLevel(1 To gMachineCount, 0 To gTotalDays - 1)

    For stationNumber = 1 To gStationCount
        For axisNumber = 1 To axisCount
            stationOffset(stationNumber, axisNumber) = TP_SHARE_FIXTURE * radiusBudget * sourceScale * _
                SourceNormal(useLinks, (stationNumber - 1) * 3 + letter(axisNumber), _
                             holeIndex)
        Next axisNumber
    Next stationNumber

    For machineNumber = 1 To gMachineCount

        For axisNumber = 1 To axisCount
            machineOffset(machineNumber, axisNumber) = TP_SHARE_MACHINE * radiusBudget * sourceScale * _
                SourceNormal(useLinks, 36 + (machineNumber - 1) * 3 + letter(axisNumber), _
                             holeIndex)
            direction(axisNumber) = SourceNormal(useLinks, 54 + (machineNumber - 1) * 3 + letter(axisNumber), _
                             holeIndex)
        Next axisNumber
        NormaliseVector direction, axisCount
        For axisNumber = 1 To axisCount
            wearDirection(machineNumber, axisNumber) = direction(axisNumber)
        Next axisNumber

        For axisNumber = 1 To axisCount
            direction(axisNumber) = SourceNormal(useLinks, 72 + (machineNumber - 1) * 3 + letter(axisNumber), _
                             holeIndex)
        Next axisNumber
        NormaliseVector direction, axisCount
        For axisNumber = 1 To axisCount
            thermalDirection(machineNumber, axisNumber) = direction(axisNumber)
        Next axisNumber

        'Tool wear: builds up over the tool's life, back to zero at a tool change.
        'Holes cut by the same tool change tools on the same days.
        If useLinks Then
            toolLife = TP_TOOL_LIFE_MIN + Int(gLinkData(90 + machineNumber, lifeIndex) * _
                                              (TP_TOOL_LIFE_MAX - TP_TOOL_LIFE_MIN + 1))
            toolAge = Int(gLinkData(96 + machineNumber, lifeIndex) * toolLife)
        Else
            toolLife = RandBetween(TP_TOOL_LIFE_MIN, TP_TOOL_LIFE_MAX)
            toolAge = RandBetween(0, toolLife - 1)
        End If

        For dayNumber = 0 To gTotalDays - 1
            If toolAge >= toolLife Then toolAge = 0
            wearLevel(machineNumber, dayNumber) = TP_SHARE_DRIFT * TP_WEAR_PART * _
                radiusBudget * toolAge / toolLife
            toolAge = toolAge + 1
        Next dayNumber

    Next machineNumber

    thermalAmplitude = TP_SHARE_DRIFT * (1# - TP_WEAR_PART) * radiusBudget

    'Sum of the fixed sources for every part.
    ReDim systematic(1 To axisCount, 1 To numberOfParts)
    ReDim stationSum(1 To gStationCount, 1 To axisCount)
    ReDim stationCountParts(1 To gStationCount)

    For partNumber = 1 To numberOfParts

        machineNumber = gMachine(partNumber)
        stationNumber = gStation(partNumber)
        thermalNow = thermalAmplitude * _
            Cos(2# * PI_VALUE * (gHourOfDay(partNumber) - TEMP_PEAK_HOUR) / 24#)

        For axisNumber = 1 To axisCount
            systematic(axisNumber, partNumber) = _
                stationOffset(stationNumber, axisNumber) + _
                machineOffset(machineNumber, axisNumber) + _
                wearLevel(machineNumber, gDayIndex(partNumber)) * wearDirection(machineNumber, axisNumber) + _
                thermalNow * thermalDirection(machineNumber, axisNumber)
            stationSum(stationNumber, axisNumber) = stationSum(stationNumber, axisNumber) + _
                systematic(axisNumber, partNumber)
        Next axisNumber

        stationCountParts(stationNumber) = stationCountParts(stationNumber) + 1

    Next partNumber

    'Average TP of the highest machine + fixture (fixed sources only).
    highestLevel = 0#

    For stationNumber = 1 To gStationCount
        If stationCountParts(stationNumber) > 0 Then
            squaredSum = 0#
            For axisNumber = 1 To axisCount
                squaredSum = squaredSum + (stationSum(stationNumber, axisNumber) / _
                    stationCountParts(stationNumber)) ^ 2
            Next axisNumber
            stationLevel = POSITION_MULTIPLIER * Sqr(squaredSum)
            If stationLevel > highestLevel Then highestLevel = stationLevel
        End If
    Next stationNumber

    '--- Part-to-part noise: whatever is left for the worst fixture --------
    baseNoise = MaximumValue(linkTolerance - highestLevel, 0.1 * linkTolerance) / _
                (3# * featureCpk) / POSITION_MULTIPLIER
    noiseScale = 1#
    systematicScale = 1#
    bestGap = 1E+30

    If gGroupNoiseSigma(noiseIndex) > 0 And baseNoise > 0 Then
        noiseScale = gGroupNoiseSigma(noiseIndex) / baseNoise
        systematicScale = gGroupSystematicScale(noiseIndex)
    End If

    ReDim coordinates(1 To axisCount, 1 To numberOfParts)
    ReDim positions(1 To numberOfParts)

    For attempt = 1 To MAX_ROW_TRIES

        noiseSigma = MaximumValue(baseNoise * noiseScale, TP_MIN_NOISE * radiusBudget)

        For partNumber = 1 To numberOfParts

            For axisNumber = 1 To axisCount
                ownNoise = TP_TOOL_OWN_NOISE * RandomStandardNormal()
                If ownNoise > 2# * TP_TOOL_OWN_NOISE Then ownNoise = 2# * TP_TOOL_OWN_NOISE
                If ownNoise < -2# * TP_TOOL_OWN_NOISE Then ownNoise = -2# * TP_TOOL_OWN_NOISE
                direction(axisNumber) = systematicScale * systematic(axisNumber, partNumber) + _
                    noiseSigma * gHoleNoise((partNumber - 1) * NOISE_SLOTS + letter(axisNumber), noiseIndex) + _
                    ownNoise
            Next axisNumber

            'Rare outlier (shared by the tool group): a kick of a few noise sigmas.
            If gHoleNoise((partNumber - 1) * NOISE_SLOTS + 4, noiseIndex) < TP_OUTLIER_PROBABILITY Then
                kickSize = (TP_OUTLIER_MIN + (TP_OUTLIER_MAX - TP_OUTLIER_MIN) * _
                            gHoleNoise((partNumber - 1) * NOISE_SLOTS + 5, noiseIndex)) * noiseSigma
                For axisNumber = 1 To axisCount
                    direction(axisNumber) = direction(axisNumber) + kickSize * _
                        gHoleNoise((partNumber - 1) * NOISE_SLOTS + 5 + letter(axisNumber), noiseIndex) / Sqr(2#)
                Next axisNumber
            End If

            'Never above the TP tolerance: scale the offset back if needed.
            squaredSum = 0#
            For axisNumber = 1 To axisCount
                squaredSum = squaredSum + direction(axisNumber) * direction(axisNumber)
            Next axisNumber

            radialValue = POSITION_MULTIPLIER * Sqr(squaredSum)

            'Never above the TP (and, for concentricity, the axis tolerance).
            radialCap = linkTolerance * 0.999
            If axisHalfLimit > 0 And POSITION_MULTIPLIER * axisHalfLimit * 0.999 < radialCap Then
                radialCap = POSITION_MULTIPLIER * axisHalfLimit * 0.999
            End If

            For axisNumber = 1 To axisCount
                If radialValue > radialCap Then
                    direction(axisNumber) = direction(axisNumber) * radialCap / radialValue
                End If
                coordinates(axisNumber, partNumber) = Round( _
                    axisNominal(axisNumber) + direction(axisNumber), OUTPUT_DECIMALS)
            Next axisNumber

        Next partNumber

        CalculatePositions coordinates, axisNominal, positions, axisCount, _
                           numberOfParts, positionTolerance

        observedCpk = GroupMinimumCpk(positions, groupIds, numberOfParts, groupCount, _
                                      True, 0#, positionTolerance)

        cpkGap = CpkBandGap(observedCpk, requiredCpk, bandWidth)

        If cpkGap < bestGap Then
            bestGap = cpkGap
            bestCpk = observedCpk
            bestNoiseSigma = noiseSigma
            bestSystematicScale = systematicScale
            CopyGroup coordinates, positions, bestCoordinates, bestPositions, _
                      axisCount, numberOfParts
        End If

        If cpkGap = 0# Then Exit For

        'Too low even with the smallest noise: scale the fixed sources back.
        If observedCpk < requiredCpk And baseNoise * noiseScale <= TP_MIN_NOISE * radiusBudget Then
            systematicScale = systematicScale * 0.9
        Else
            noiseScale = NextSpreadScale(noiseScale, observedCpk, featureCpk)
        End If

    Next attempt

    'The first hole of a tool group sets the noise and scale for the rest.
    If gGroupNoiseSigma(noiseIndex) <= 0 Then
        gGroupNoiseSigma(noiseIndex) = bestNoiseSigma
        gGroupSystematicScale(noiseIndex) = bestSystematicScale
    End If

End Sub

' Generates the linked concentricity pair (see LINK_ constants) in one go.
' Axis k=1 takes cos(angle), axis k=2 takes sin(angle) of the radial offset
' (radial offset = concentricity / POSITION_MULTIPLIER).
Private Function GenerateLinkedConcentricity( _
    ByRef axisRowsA() As Long, _
    ByVal rowA As Long, _
    ByRef axisRowsB() As Long, _
    ByVal rowB As Long, _
    ByRef nominals As Variant, _
    ByRef uppers As Variant, _
    ByRef lowers As Variant, _
    ByRef results() As Variant, _
    ByVal numberOfParts As Long) As Boolean

    Dim axisNominalA(1 To 2) As Double
    Dim axisNominalB(1 To 2) As Double
    Dim axisLowerUnused As Double
    Dim axisUpperUnused As Double
    Dim concNominal As Double
    Dim concLower As Double
    Dim concUpper As Double
    Dim concToleranceA As Double
    Dim concToleranceB As Double
    Dim axisLimitA As Double
    Dim axisLimitB As Double
    Dim axisHalf As Double

    Dim dayLevel() As Double
    Dim fixtureNumber As Long
    Dim signFirst As Double
    Dim signSecond As Double

    Dim level As Double
    Dim endLevel As Double
    Dim regimeDays As Long
    Dim dayNumber As Long
    Dim offset As Long
    Dim ceilingValue As Double

    Dim partNumber As Long
    Dim axisNumber As Long
    Dim meanLevel As Double
    Dim concA As Double
    Dim concB As Double
    Dim radiusA As Double
    Dim radiusB As Double
    Dim angleA As Double
    Dim angleB As Double
    Dim deviationA(1 To 2) As Double
    Dim deviationB(1 To 2) As Double
    Dim valueA(1 To 2) As Double
    Dim valueB(1 To 2) As Double
    Dim positionA As Double
    Dim positionB As Double
    Dim differenceTarget As Double

    GenerateLinkedConcentricity = False

    If gTotalDays < 1 Then Exit Function

    'Axis nominals and limits (35% of the concentricity upper limit).
    If Not TryGetFeatureLimits(nominals(rowA), uppers(rowA), lowers(rowA), _
                               concNominal, concLower, concUpper) Then Exit Function
    concToleranceA = concUpper - concNominal
    axisLimitA = concToleranceA * CONC_AXIS_FACTOR

    If Not TryGetFeatureLimits(nominals(rowB), uppers(rowB), lowers(rowB), _
                               concNominal, concLower, concUpper) Then Exit Function
    concToleranceB = concUpper - concNominal
    axisLimitB = concToleranceB * CONC_AXIS_FACTOR

    For axisNumber = 1 To 2

        If Not TryGetFeatureLimits(nominals(axisRowsA(axisNumber)), _
                uppers(axisRowsA(axisNumber)), lowers(axisRowsA(axisNumber)), _
                axisNominalA(axisNumber), axisLowerUnused, axisUpperUnused) Then Exit Function

        axisHalf = MinimumValue(axisUpperUnused - axisNominalA(axisNumber), _
                                axisNominalA(axisNumber) - axisLowerUnused)
        If axisHalf > 0 And axisHalf < axisLimitA Then axisLimitA = axisHalf

        If Not TryGetFeatureLimits(nominals(axisRowsB(axisNumber)), _
                uppers(axisRowsB(axisNumber)), lowers(axisRowsB(axisNumber)), _
                axisNominalB(axisNumber), axisLowerUnused, axisUpperUnused) Then Exit Function

        axisHalf = MinimumValue(axisUpperUnused - axisNominalB(axisNumber), _
                                axisNominalB(axisNumber) - axisLowerUnused)
        If axisHalf > 0 And axisHalf < axisLimitB Then axisLimitB = axisHalf

    Next axisNumber

    If axisLimitA <= 0 Or axisLimitB <= 0 Then Exit Function

    'Target ceiling leaves room for rounding of the axes.
    ceilingValue = LINK_MAX_CONC - 0.0003

    '-----------------------------------------------------------
    ' Daily level: climbs towards the upper limit, then a reaction
    ' adjustment brings it lower; some stretches stay level.
    '-----------------------------------------------------------
    ReDim dayLevel(1 To gStationCount, 0 To gTotalDays - 1)

    'Each machine + fixture combination has its own, independent level history.
    For fixtureNumber = 1 To gStationCount

        level = LINK_START_MIN + (LINK_START_MAX - LINK_START_MIN) * Rnd()
        dayNumber = 0

        Do While dayNumber < gTotalDays

            regimeDays = RandBetween(LINK_MIN_REGIME_DAYS, LINK_MAX_REGIME_DAYS)

            If Rnd() < LINK_STEADY_PROBABILITY Then
                endLevel = level
            Else
                endLevel = LINK_PEAK_MIN + (LINK_PEAK_MAX - LINK_PEAK_MIN) * Rnd()
            End If

            For offset = 0 To regimeDays - 1

                If dayNumber + offset > gTotalDays - 1 Then Exit For

                dayLevel(fixtureNumber, dayNumber + offset) = _
                    level + (endLevel - level) * offset / regimeDays

            Next offset

            dayNumber = dayNumber + regimeDays

            If endLevel >= LINK_ADJUST_LEVEL Then
                'Reaction adjustment: the level is brought back lower.
                level = LINK_RESET_MIN + (LINK_RESET_MAX - LINK_RESET_MIN) * Rnd()
            Else
                level = endLevel
            End If

        Loop

    Next fixtureNumber

    'Both axes keep the same signs for the whole run.
    signFirst = IIf(Rnd() < 0.5, -1#, 1#)
    signSecond = IIf(Rnd() < 0.5, -1#, 1#)

    For partNumber = 1 To numberOfParts

        meanLevel = dayLevel(gStation(partNumber), gDayIndex(partNumber))

        concA = RandomTruncatedNormal(meanLevel, LINK_NOISE, LINK_MIN_CONC, ceilingValue)

        'Second concentricity: same value or a couple of microns apart.
        differenceTarget = (Rnd() - 0.5) * 2# * LINK_MAX_DIFF
        concB = concA + differenceTarget

        If concB > ceilingValue Then concB = concA - Abs(differenceTarget)
        If concB < LINK_MIN_CONC Then concB = concA + Abs(differenceTarget)

        radiusA = concA / POSITION_MULTIPLIER
        radiusB = concB / POSITION_MULTIPLIER

        'Same logic for both pairs of axes: almost the same angle.
        angleA = MinimumValue(MaximumValue( _
            LINK_ANGLE_DEG + 3# * RandomStandardNormal(), _
            LINK_ANGLE_DEG - LINK_ANGLE_RANGE_DEG), _
            LINK_ANGLE_DEG + LINK_ANGLE_RANGE_DEG)

        angleB = MinimumValue(MaximumValue( _
            angleA + (Rnd() - 0.5) * 3#, _
            LINK_ANGLE_DEG - LINK_ANGLE_RANGE_DEG), _
            LINK_ANGLE_DEG + LINK_ANGLE_RANGE_DEG)

        angleA = angleA * PI_VALUE / 180#
        angleB = angleB * PI_VALUE / 180#

        deviationA(1) = MinimumValue(radiusA * Cos(angleA), axisLimitA)
        deviationA(2) = MinimumValue(radiusA * Sin(angleA), axisLimitA)
        deviationB(1) = MinimumValue(radiusB * Cos(angleB), axisLimitB)
        deviationB(2) = MinimumValue(radiusB * Sin(angleB), axisLimitB)

        valueA(1) = Round(axisNominalA(1) + signFirst * deviationA(1), OUTPUT_DECIMALS)
        valueA(2) = Round(axisNominalA(2) + signSecond * deviationA(2), OUTPUT_DECIMALS)
        valueB(1) = Round(axisNominalB(1) + signFirst * deviationB(1), OUTPUT_DECIMALS)
        valueB(2) = Round(axisNominalB(2) + signSecond * deviationB(2), OUTPUT_DECIMALS)

        'Concentricity is calculated from the rounded axis values.
        positionA = Round(POSITION_MULTIPLIER * Sqr( _
            (valueA(1) - axisNominalA(1)) ^ 2 + (valueA(2) - axisNominalA(2)) ^ 2), _
            OUTPUT_DECIMALS)

        positionB = Round(POSITION_MULTIPLIER * Sqr( _
            (valueB(1) - axisNominalB(1)) ^ 2 + (valueB(2) - axisNominalB(2)) ^ 2), _
            OUTPUT_DECIMALS)

        For axisNumber = 1 To 2
            results(axisRowsA(axisNumber), partNumber) = valueA(axisNumber)
            results(axisRowsB(axisNumber), partNumber) = valueB(axisNumber)
        Next axisNumber

        results(rowA, partNumber) = MinimumValue(positionA, LINK_MAX_CONC)
        results(rowB, partNumber) = MinimumValue(positionB, LINK_MAX_CONC)

    Next partNumber

    GenerateLinkedConcentricity = True

End Function

' Fills one feature series. Each machine + fixture combination ("station") has
' its OWN level or calendar profile (built by BuildFixtureProfile), independent
' of every other station and feature/axis, so machines running on the same day
' sit at different values. Cast features depend on the die number instead.
Private Sub FillSeries( _
    ByRef values() As Double, _
    ByVal numberOfParts As Long, _
    ByVal lowerLimit As Double, _
    ByVal upperLimit As Double, _
    ByVal baseMean As Double, _
    ByVal sdTotal As Double, _
    ByVal useMachine As Boolean, _
    ByVal forceDrift As Boolean)

    Dim driftShare As Double
    Dim machineShare As Double
    Dim residualShare As Double

    Dim sdDrift As Double
    Dim sdMachine As Double
    Dim sdResidual As Double
    Dim amplitude As Double

    Dim machineOffset() As Double
    Dim fixtureLevel() As Double
    Dim dieOffset(0 To 99) As Double
    Dim dieNumber As Long
    Dim stationNumber As Long
    Dim profile() As Double
    Dim splitOffset(1 To 2) As Double

    Dim followsRegimes As Boolean
    Dim expectedMean As Double
    Dim partNumber As Long
    Dim fixtureNumber As Long
    Dim machineNumber As Long

    '-----------------------------------------------------------
    ' Cast feature: the die decides the average (no machine / fixture)
    '-----------------------------------------------------------
    If gCastMode And gUseStructure Then

        sdDrift = sdTotal * Sqr(CAST_DIE_SHARE)
        sdResidual = sdTotal * Sqr(1# - CAST_DIE_SHARE)

        For dieNumber = 0 To 99
            dieOffset(dieNumber) = MinimumValue(MaximumValue( _
                sdDrift * RandomStandardNormal(), -2.5 * sdDrift), 2.5 * sdDrift)
        Next dieNumber

        For partNumber = 1 To numberOfParts

            dieNumber = gDie(partNumber)
            If dieNumber < 0 Or dieNumber > 99 Then dieNumber = 0

            expectedMean = MinimumValue(MaximumValue( _
                baseMean + dieOffset(dieNumber), lowerLimit), upperLimit)

            values(partNumber) = RandomTruncatedNormal( _
                expectedMean, sdResidual, lowerLimit, upperLimit)

        Next partNumber

        Exit Sub

    End If

    If gUseStructure Then

        'Axis deviations of TP groups always follow regimes (forceDrift);
        'other features do so at random, the rest keep one fixed offset.
        followsRegimes = forceDrift Or (Rnd() < DRIFT_FEATURE_PROBABILITY)

        If followsRegimes Then
            driftShare = FIXTURE_DRIFT_SHARE
        Else
            driftShare = FIXTURE_LEVEL_SHARE
        End If

        If useMachine Then machineShare = MACHINE_SHARE

    End If

    'Always leave some part-to-part variation.
    If driftShare + machineShare > 0.9 Then driftShare = 0.9 - machineShare

    residualShare = 1# - driftShare - machineShare

    sdDrift = sdTotal * Sqr(driftShare)
    sdMachine = sdTotal * Sqr(machineShare)
    sdResidual = sdTotal * Sqr(residualShare)

    'Each machine gets its own average offset.
    If machineShare > 0 Then

        ReDim machineOffset(1 To gMachineCount)

        For machineNumber = 1 To gMachineCount
            machineOffset(machineNumber) = MinimumValue( _
                MaximumValue(sdMachine * RandomStandardNormal(), _
                             -2.5 * sdMachine), _
                2.5 * sdMachine)
        Next machineNumber

    End If

    If driftShare > 0 Then

        amplitude = sdDrift * Sqr(12#)

        'Extra, fixed difference between the two fixtures (concentricity axes).
        If gFixtureSplit > 0 Then
            splitOffset(1) = gFixtureSplit * amplitude
            If Rnd() < 0.5 Then splitOffset(1) = -splitOffset(1)
            splitOffset(2) = -splitOffset(1)
        End If

        If followsRegimes Then

            'Diameters wear per MACHINE (both fixtures share the profile);
            'all other features follow a profile per fixture.
            If useMachine Then
                ReDim profile(1 To gMachineCount, 0 To gTotalDays - 1)

                For machineNumber = 1 To gMachineCount
                    BuildFixtureProfile profile, machineNumber, amplitude, True
                Next machineNumber
            Else
                ReDim profile(1 To gStationCount, 0 To gTotalDays - 1)

                For stationNumber = 1 To gStationCount
                    BuildFixtureProfile profile, stationNumber, amplitude, False
                Next stationNumber
            End If

        Else

            ReDim fixtureLevel(1 To gStationCount)

            For stationNumber = 1 To gStationCount
                fixtureLevel(stationNumber) = (Rnd() - 0.5) * amplitude
            Next stationNumber

        End If

    End If

    For partNumber = 1 To numberOfParts

        expectedMean = baseMean

        If driftShare > 0 Then

            If followsRegimes Then
                If useMachine Then
                    expectedMean = expectedMean + profile(gMachine(partNumber), gDayIndex(partNumber))
                Else
                    expectedMean = expectedMean + profile(gStation(partNumber), gDayIndex(partNumber))
                End If
            Else
                expectedMean = expectedMean + fixtureLevel(gStation(partNumber))
            End If

        End If

        If driftShare > 0 And gFixtureSplit > 0 Then
            expectedMean = expectedMean + splitOffset(gFixture(partNumber))
        End If

        If machineShare > 0 Then
            expectedMean = expectedMean + machineOffset(gMachine(partNumber))
        End If

        expectedMean = MinimumValue( _
            MaximumValue(expectedMean, lowerLimit), upperLimit)

        values(partNumber) = RandomTruncatedNormal( _
            expectedMean, sdResidual, lowerLimit, upperLimit)

    Next partNumber

End Sub

' Builds the average level of ONE fixture (or, for diameters, ONE machine)
' for every production day.
' The timeline is cut into regimes (MIN_REGIME_DAYS..MAX_REGIME_DAYS):
'   steady regime : the level stays around one value (can last weeks)
'   drift regime  : the level moves slowly up or down
' At the end of a regime the level either restarts near the start level
' (a reset) or carries on from where it ended with a small step.
' DIAMETERS (isDiameter = True) only drift DOWN towards the lower limit,
' with much longer regimes, and never step upwards except at a reset.
Private Sub BuildFixtureProfile( _
    ByRef profile() As Double, _
    ByVal fixtureNumber As Long, _
    ByVal amplitude As Double, _
    ByVal isDiameter As Boolean)

    Dim dayNumber As Long
    Dim regimeDays As Long
    Dim offset As Long
    Dim startLevel As Double
    Dim endLevel As Double
    Dim limitLevel As Double
    Dim isDrift As Boolean

    limitLevel = 0.5 * amplitude

    If isDiameter Then
        startLevel = (0.2 + 0.3 * Rnd()) * amplitude    'room to wear downwards
    Else
        startLevel = (Rnd() - 0.5) * amplitude
    End If

    dayNumber = 0

    Do While dayNumber < gTotalDays

        If isDiameter Then
            regimeDays = RandBetween(DIAMETER_MIN_REGIME_DAYS, DIAMETER_MAX_REGIME_DAYS)
            isDrift = (Rnd() < DIAMETER_DRIFT_PROBABILITY)
        Else
            regimeDays = RandBetween(MIN_REGIME_DAYS, MAX_REGIME_DAYS)
            isDrift = (Rnd() < DRIFT_REGIME_PROBABILITY)
        End If

        If isDrift Then

            If isDiameter Then
                endLevel = startLevel - (0.3 + 0.5 * Rnd()) * amplitude
            Else
                endLevel = startLevel + (0.3 + 0.5 * Rnd()) * amplitude

                If Rnd() < 0.5 Then
                    endLevel = startLevel - (endLevel - startLevel)
                End If
            End If

            endLevel = MinimumValue(MaximumValue(endLevel, -limitLevel), limitLevel)

        Else

            endLevel = startLevel

        End If

        For offset = 0 To regimeDays - 1

            If dayNumber + offset > gTotalDays - 1 Then Exit For

            profile(fixtureNumber, dayNumber + offset) = _
                startLevel + (endLevel - startLevel) * offset / regimeDays

        Next offset

        dayNumber = dayNumber + regimeDays

        If isDiameter Then

            If Rnd() < DIAMETER_RESET_PROBABILITY Then
                startLevel = (0.2 + 0.3 * Rnd()) * amplitude
            Else
                startLevel = endLevel            'never steps upwards
            End If

        Else

            If Rnd() < REGIME_RESET_PROBABILITY Then
                startLevel = (Rnd() - 0.5) * REGIME_RESET_SPREAD * amplitude
            Else
                startLevel = endLevel + (Rnd() - 0.5) * 0.4 * amplitude
            End If

        End If

        startLevel = MinimumValue(MaximumValue(startLevel, -limitLevel), limitLevel)

    Loop

End Sub

Private Function ObservedCpkTwoSided( _
    ByRef values() As Double, _
    ByVal numberOfParts As Long, _
    ByVal lowerLimit As Double, _
    ByVal upperLimit As Double) As Double

    Dim meanValue As Double
    Dim sampleSigma As Double

    If Not SampleStatistics(values, numberOfParts, meanValue, sampleSigma) Then
        ObservedCpkTwoSided = 1E+30       'cannot be judged: accept
        Exit Function
    End If

    ObservedCpkTwoSided = MinimumValue( _
        upperLimit - meanValue, meanValue - lowerLimit) / (3# * sampleSigma)

End Function

Private Function ObservedCpkUpper( _
    ByRef values() As Double, _
    ByVal numberOfParts As Long, _
    ByVal upperLimit As Double) As Double

    Dim meanValue As Double
    Dim sampleSigma As Double

    If Not SampleStatistics(values, numberOfParts, meanValue, sampleSigma) Then
        ObservedCpkUpper = 1E+30
        Exit Function
    End If

    ObservedCpkUpper = (upperLimit - meanValue) / (3# * sampleSigma)

End Function

' Mean and sample standard deviation. False if they cannot be used.
Private Function SampleStatistics( _
    ByRef values() As Double, _
    ByVal numberOfParts As Long, _
    ByRef meanValue As Double, _
    ByRef sampleSigma As Double) As Boolean

    Dim total As Double
    Dim squares As Double
    Dim partNumber As Long

    SampleStatistics = False

    If numberOfParts < 2 Then Exit Function

    For partNumber = 1 To numberOfParts
        total = total + values(partNumber)
    Next partNumber

    meanValue = total / numberOfParts

    For partNumber = 1 To numberOfParts
        squares = squares + (values(partNumber) - meanValue) ^ 2
    Next partNumber

    sampleSigma = Sqr(squares / (numberOfParts - 1))

    If sampleSigma <= 0 Then Exit Function

    SampleStatistics = True

End Function

' Last word of a feature name, upper case (e.g. "DRF", "Y", "D").
Private Function LastWord(ByVal featureName As String) As String

    Dim spacePosition As Long

    featureName = UCase$(Trim$(featureName))
    spacePosition = InStrRev(featureName, " ")

    If spacePosition = 0 Then
        LastWord = featureName
    Else
        LastWord = Mid$(featureName, spacePosition + 1)
    End If

End Function

' Feature name without its last word, upper case.
Private Function StemOf(ByVal featureName As String) As String

    Dim spacePosition As Long

    featureName = UCase$(Trim$(featureName))
    spacePosition = InStrRev(featureName, " ")

    If spacePosition = 0 Then
        StemOf = featureName
    Else
        StemOf = Trim$(Left$(featureName, spacePosition - 1))
    End If

End Function

' Second-to-last word of a feature name, upper case (the geometry name
' in names such as "DATUM_M_POSITION_TO_W DAT_M_CIR Y" -> "DAT_M_CIR").
Private Function SecondLastWord(ByVal featureName As String) As String

    SecondLastWord = LastWord(StemOf(featureName))

End Function

' Cpk required for a tolerance band width, from TIER_TABLE.
' Never higher than the minimum Cpk entered by the user.
Private Function RequiredCpkForBand( _
    ByVal bandWidth As Double, _
    ByVal minimumCpk As Double) As Double

    Dim tiers() As String
    Dim pair() As String
    Dim tierNumber As Long

    RequiredCpkForBand = minimumCpk

    If Len(Trim$(TIER_TABLE)) = 0 Then Exit Function

    tiers = Split(TIER_TABLE, ",")

    For tierNumber = LBound(tiers) To UBound(tiers)

        pair = Split(Trim$(tiers(tierNumber)), ":")

        If UBound(pair) = 1 Then

            'Val always reads "." as the decimal point.
            If bandWidth < Val(pair(0)) Then
                RequiredCpkForBand = MinimumValue(minimumCpk, Val(pair(1)))
                Exit Function
            End If

        End If

    Next tierNumber

End Function

Private Function IsAxisWord(ByVal word As String) As Boolean

    IsAxisWord = _
        InStr(1, "," & AXIS_WORDS & ",", "," & word & ",", _
              vbTextCompare) > 0

End Function

' Group number of every part: machine + fixture (GROUP_STATION), machine
' (GROUP_MACHINE) or 1 for all parts (GROUP_ALL), for the current operation.
' Returns the number of groups.
Private Function BuildGroupIds( _
    ByVal groupKind As Long, _
    ByRef groupIds() As Long, _
    ByVal numberOfParts As Long) As Long

    Dim partNumber As Long

    ReDim groupIds(1 To numberOfParts)

    For partNumber = 1 To numberOfParts
        Select Case groupKind
            Case GROUP_STATION: groupIds(partNumber) = gStation(partNumber)
            Case GROUP_MACHINE: groupIds(partNumber) = gMachine(partNumber)
            Case Else: groupIds(partNumber) = 1
        End Select
    Next partNumber

    Select Case groupKind
        Case GROUP_STATION: BuildGroupIds = gStationCount
        Case GROUP_MACHINE: BuildGroupIds = gMachineCount
        Case Else: BuildGroupIds = 1
    End Select

End Function

' The numeric results of one row (errors and blanks left out) with the group
' number of each; returns the group numbers, fills values().
Private Function CompactGroupIds( _
    ByRef results() As Variant, _
    ByVal rowIndex As Long, _
    ByVal numberOfParts As Long, _
    ByRef partGroupIds() As Long, _
    ByRef values() As Double) As Long()

    Dim compactIds() As Long
    Dim partNumber As Long
    Dim valueCount As Long

    ReDim compactIds(1 To numberOfParts)
    ReDim values(1 To numberOfParts)

    For partNumber = 1 To numberOfParts

        If Not IsError(results(rowIndex, partNumber)) Then

            If IsNumeric(results(rowIndex, partNumber)) _
               And Not IsEmpty(results(rowIndex, partNumber)) Then

                valueCount = valueCount + 1
                values(valueCount) = CDbl(results(rowIndex, partNumber))
                compactIds(valueCount) = partGroupIds(partNumber)

            End If

        End If

    Next partNumber

    CompactGroupIds = compactIds

End Function

' Lowest Cpk among the groups. Groups with at least MIN_GROUP_PARTS values use
' their own sigma; smaller groups (2+ values) use their own mean with the pooled
' within-group sigma, so short runs are still judged per group.
' upperOnly: Cpk = (upper - mean) / 3 sigma (TP, concentricity).
' If no group has enough values, the Cpk of all values is returned.
' 1E+30 means "cannot be judged" (fewer than 2 values or no spread).
Private Function GroupMinimumCpk( _
    ByRef values() As Double, _
    ByRef groupIds() As Long, _
    ByVal valueCount As Long, _
    ByVal groupCount As Long, _
    ByVal upperOnly As Boolean, _
    ByVal lowerLimit As Double, _
    ByVal upperLimit As Double) As Double

    Dim groupN() As Long
    Dim groupSum() As Double
    Dim groupSquares() As Double
    Dim index As Long
    Dim groupNumber As Long
    Dim groupCpk As Double
    Dim lowestCpk As Double
    Dim judged As Boolean
    Dim totalN As Long
    Dim totalSum As Double
    Dim totalSquares As Double
    Dim shift As Double
    Dim shiftedValue As Double
    Dim pooledSquares As Double
    Dim pooledFreedom As Long
    Dim meanValue As Double
    Dim sigma As Double

    lowestCpk = 1E+30

    'Work with values relative to the first one (keeps the sums of squares accurate).
    If valueCount >= 1 Then shift = values(1)

    If groupCount < 1 Then groupCount = 1

    ReDim groupN(1 To groupCount)
    ReDim groupSum(1 To groupCount)
    ReDim groupSquares(1 To groupCount)

    For index = 1 To valueCount

        groupNumber = groupIds(index)
        If groupNumber < 1 Or groupNumber > groupCount Then groupNumber = 1

        shiftedValue = values(index) - shift

        groupN(groupNumber) = groupN(groupNumber) + 1
        groupSum(groupNumber) = groupSum(groupNumber) + shiftedValue
        groupSquares(groupNumber) = groupSquares(groupNumber) + shiftedValue * shiftedValue

        totalN = totalN + 1
        totalSum = totalSum + shiftedValue
        totalSquares = totalSquares + shiftedValue * shiftedValue

    Next index

    'Pooled within-group variation (used for groups too small for their own sigma).
    For groupNumber = 1 To groupCount
        If groupN(groupNumber) >= 2 Then
            pooledSquares = pooledSquares + groupSquares(groupNumber) - _
                groupSum(groupNumber) * groupSum(groupNumber) / groupN(groupNumber)
            pooledFreedom = pooledFreedom + groupN(groupNumber) - 1
        End If
    Next groupNumber

    For groupNumber = 1 To groupCount

        If groupN(groupNumber) >= MIN_GROUP_PARTS Then

            judged = True
            groupCpk = CpkFromSums(groupN(groupNumber), groupSum(groupNumber), _
                                   groupSquares(groupNumber), upperOnly, _
                                   lowerLimit - shift, upperLimit - shift)

            If groupCpk < lowestCpk Then lowestCpk = groupCpk

        ElseIf groupN(groupNumber) >= 2 And pooledFreedom > 0 And pooledSquares > 1E-20 Then

            'Small group: its own mean with the pooled within-group sigma.
            judged = True
            meanValue = groupSum(groupNumber) / groupN(groupNumber)
            sigma = Sqr(pooledSquares / pooledFreedom)

            If upperOnly Then
                groupCpk = (upperLimit - shift - meanValue) / (3# * sigma)
            Else
                groupCpk = MinimumValue(upperLimit - shift - meanValue, _
                                        meanValue - (lowerLimit - shift)) / (3# * sigma)
            End If

            If groupCpk < lowestCpk Then lowestCpk = groupCpk

        End If

    Next groupNumber

    If Not judged Then
        lowestCpk = CpkFromSums(totalN, totalSum, totalSquares, upperOnly, _
                                lowerLimit - shift, upperLimit - shift)
    End If

    GroupMinimumCpk = lowestCpk

End Function

Private Function CpkFromSums( _
    ByVal countValue As Long, _
    ByVal sumValue As Double, _
    ByVal squaresValue As Double, _
    ByVal upperOnly As Boolean, _
    ByVal lowerLimit As Double, _
    ByVal upperLimit As Double) As Double

    Dim meanValue As Double
    Dim variance As Double
    Dim sigma As Double

    CpkFromSums = 1E+30

    If countValue < 2 Then Exit Function

    meanValue = sumValue / countValue
    variance = (squaresValue - countValue * meanValue * meanValue) / (countValue - 1)

    If variance <= 1E-20 Then Exit Function

    sigma = Sqr(variance)

    If upperOnly Then
        CpkFromSums = (upperLimit - meanValue) / (3# * sigma)
    Else
        CpkFromSums = MinimumValue(upperLimit - meanValue, meanValue - lowerLimit) / (3# * sigma)
    End If

End Function

' How far a Cpk is outside the accepted band [required, required + bandWidth]
' (0 = inside).
Private Function CpkBandGap( _
    ByVal observedCpk As Double, _
    ByVal requiredCpk As Double, _
    ByVal bandWidth As Double) As Double

    If observedCpk < requiredCpk Then
        CpkBandGap = requiredCpk - observedCpk
    ElseIf observedCpk > requiredCpk + bandWidth Then
        CpkBandGap = observedCpk - requiredCpk - bandWidth
    Else
        CpkBandGap = 0#
    End If

End Function

' Widens the spread when the Cpk came out above the target, narrows it when
' below (Cpk is roughly inversely proportional to the spread).
Private Function NextSpreadScale( _
    ByVal spreadScale As Double, _
    ByVal observedCpk As Double, _
    ByVal targetCpk As Double) As Double

    Dim factor As Double

    If observedCpk > 1E+29 Then
        factor = 1.5
    ElseIf observedCpk <= 0# Then
        factor = 0.5
    Else
        factor = (observedCpk / targetCpk) ^ 0.8
        If factor < 0.5 Then factor = 0.5
        If factor > 2# Then factor = 2#
    End If

    NextSpreadScale = spreadScale * factor

End Function

' Random direction: a unit vector with axisCount components.
Private Sub RandomUnitVector(ByRef direction() As Double, ByVal axisCount As Long)

    Dim axisNumber As Long
    Dim vectorLength As Double

    Do
        vectorLength = 0#
        For axisNumber = 1 To axisCount
            direction(axisNumber) = RandomStandardNormal()
            vectorLength = vectorLength + direction(axisNumber) * direction(axisNumber)
        Next axisNumber
    Loop While vectorLength < 0.000001

    vectorLength = Sqr(vectorLength)

    For axisNumber = 1 To axisCount
        direction(axisNumber) = direction(axisNumber) / vectorLength
    Next axisNumber

End Sub

Private Function RandBetween(ByVal lowValue As Long, ByVal highValue As Long) As Long

    RandBetween = lowValue + Int(Rnd() * (highValue - lowValue + 1))

End Function

Private Function IsDiameterWord(ByVal word As String) As Boolean

    IsDiameterWord = _
        InStr(1, "," & DIAMETER_TOKENS & ",", "," & word & ",", _
              vbTextCompare) > 0

End Function

Private Function IsZeroWidthTolerance( _
    ByVal nominalValue As Variant, _
    ByVal upperTolerance As Variant, _
    ByVal lowerTolerance As Variant) As Boolean

    Dim nominal As Double
    Dim lowerSpec As Double
    Dim upperSpec As Double

    IsZeroWidthTolerance = False

    If TryGetFeatureLimits(nominalValue, upperTolerance, lowerTolerance, _
                           nominal, lowerSpec, upperSpec) Then

        IsZeroWidthTolerance = NumbersAreEqual(lowerSpec, upperSpec)

    End If

End Function

Private Function TryGetFeatureLimits( _
    ByVal nominalValue As Variant, _
    ByVal upperTolerance As Variant, _
    ByVal lowerTolerance As Variant, _
    ByRef nominal As Double, _
    ByRef lowerSpec As Double, _
    ByRef upperSpec As Double) As Boolean

    Dim calculatedLimit1 As Double
    Dim calculatedLimit2 As Double

    TryGetFeatureLimits = False

    If IsError(nominalValue) _
       Or IsError(upperTolerance) _
       Or IsError(lowerTolerance) Then
        Exit Function
    End If

    'Note: IsNumeric(Empty) is True, so a blank cell counts as 0.
    If Not IsNumeric(nominalValue) _
       Or Not IsNumeric(upperTolerance) _
       Or Not IsNumeric(lowerTolerance) Then
        Exit Function
    End If

    nominal = CDbl(nominalValue)

    calculatedLimit1 = nominal + CDbl(upperTolerance)
    calculatedLimit2 = nominal + CDbl(lowerTolerance)

    lowerSpec = MinimumValue(calculatedLimit1, calculatedLimit2)
    upperSpec = MaximumValue(calculatedLimit1, calculatedLimit2)

    TryGetFeatureLimits = True

End Function

' Score (about standard normal) that sets where a feature sits in its
' tolerance: negative = towards the lower limit, positive = upper.
' Part of it is shared by the features cut with the same tool (diameters of
' the same size and tolerance in the same op) or in the same op; bores lean
' low (undersize) and outside diameters high (oversize).
Private Function FeatureOffsetScore( _
    ByVal featureName As String, _
    ByVal isDiameter As Boolean, _
    ByVal operationIndex As Long, _
    ByVal nominal As Double, _
    ByVal lowerSpec As Double, _
    ByVal upperSpec As Double) As Double

    Dim shareKey As String
    Dim shareFraction As Double
    Dim score As Double

    If gCastMode Then
        shareKey = ""
    ElseIf isDiameter Then
        shareKey = ToolKey(operationIndex, nominal, lowerSpec, upperSpec)
        shareFraction = OFFSET_SHARE_TOOL
    ElseIf NumbersAreEqual(nominal, 0#) And NumbersAreEqual(lowerSpec, 0#) Then
        shareKey = ""      'form feature (flatness, perpendicularity, ...)
    Else
        shareKey = "F|" & operationIndex
        shareFraction = OFFSET_SHARE_OP
    End If

    If Len(shareKey) > 0 Then
        score = shareFraction * SharedScore(shareKey) + _
                Sqr(1# - shareFraction * shareFraction) * RandomStandardNormal()
    Else
        score = RandomStandardNormal()
    End If

    If isDiameter And Not gCastMode Then
        If IsOutsideDiameter(featureName) Then
            score = score + SAFE_SIDE_BIAS
        Else
            score = score - SAFE_SIDE_BIAS
        End If
    End If

    FeatureOffsetScore = score

End Function

' Key of the tool that finishes a diameter: op + size + tolerance.
Private Function ToolKey( _
    ByVal operationIndex As Long, _
    ByVal nominal As Double, _
    ByVal lowerSpec As Double, _
    ByVal upperSpec As Double) As String

    ToolKey = "D|" & operationIndex & "|" & Format(nominal, "0.000") & _
              "|" & Format(lowerSpec - nominal, "0.000") & _
              "|" & Format(upperSpec - nominal, "0.000")

End Function

' Number from 0 to 1 that places the feature's Cp between the requirement
' and requirement + CP_SPREAD. Diameters cut by the same tool get similar
' numbers (OFFSET_SHARE_CP shared); everything else is uniform at random.
Private Function FeatureCpDraw( _
    ByVal isDiameter As Boolean, _
    ByVal operationIndex As Long, _
    ByVal nominal As Double, _
    ByVal lowerSpec As Double, _
    ByVal upperSpec As Double) As Double

    Dim score As Double

    If isDiameter And Not gCastMode Then
        score = OFFSET_SHARE_CP * _
                SharedScore("C|" & ToolKey(operationIndex, nominal, lowerSpec, upperSpec)) + _
                Sqr(1# - OFFSET_SHARE_CP * OFFSET_SHARE_CP) * RandomStandardNormal()
        'Logistic approximation of the normal distribution -> 0..1
        FeatureCpDraw = 1# / (1# + Exp(-1.702 * score))
    Else
        FeatureCpDraw = Rnd()
    End If

End Function

' Standard normal score shared by every feature with the same key
' (drawn the first time the key is used in the current product).
Private Function SharedScore(ByVal shareKey As String) As Double

    Dim index As Long

    For index = 1 To gShareCount
        If gShareKeys(index) = shareKey Then
            SharedScore = gShareScores(index)
            Exit Function
        End If
    Next index

    gShareCount = gShareCount + 1

    If gShareCount > UBound(gShareKeys) Then
        ReDim Preserve gShareKeys(1 To gShareCount * 2)
        ReDim Preserve gShareScores(1 To gShareCount * 2)
    End If

    gShareKeys(gShareCount) = shareKey
    gShareScores(gShareCount) = RandomStandardNormal()
    SharedScore = gShareScores(gShareCount)

End Function

' True if the diameter name says it is an outside diameter (OD_NAME_PIECES).
Private Function IsOutsideDiameter(ByVal featureName As String) As Boolean

    Dim pieces() As String
    Dim index As Long

    pieces = Split(OD_NAME_PIECES, ",")

    For index = LBound(pieces) To UBound(pieces)
        If Len(pieces(index)) > 0 Then
            If InStr(1, featureName, pieces(index), vbTextCompare) > 0 Then
                IsOutsideDiameter = True
                Exit Function
            End If
        End If
    Next index

End Function

' Standard normal number (mean 0, sigma 1) - Box-Muller method.
' Each pass makes two numbers; the second is kept for the next call.
Private Function RandomStandardNormal() As Double

    Dim u1 As Double
    Dim u2 As Double
    Dim radius As Double
    Dim angle As Double

    If hasSpareNormal Then
        hasSpareNormal = False
        RandomStandardNormal = spareNormal
        Exit Function
    End If

    Do
        u1 = Rnd()
    Loop While u1 <= 0#        'Rnd can return 0; Log(0) is invalid

    u2 = Rnd()

    radius = Sqr(-2# * Log(u1))
    angle = 6.28318530717959 * u2

    spareNormal = radius * Sin(angle)
    hasSpareNormal = True

    RandomStandardNormal = radius * Cos(angle)

End Function

' Normal distribution cut off at the limits. Values outside the
' limits are redrawn (exact truncated normal, no pile-up at the
' limits). The clamp at the end is only a last-resort fallback.
Private Function RandomTruncatedNormal( _
    ByVal processMean As Double, _
    ByVal standardDeviation As Double, _
    ByVal lowerLimit As Double, _
    ByVal upperLimit As Double) As Double

    Dim generatedValue As Double
    Dim tries As Long

    If standardDeviation <= 0 Or upperLimit <= lowerLimit Then
        RandomTruncatedNormal = processMean
        Exit Function
    End If

    For tries = 1 To MAX_REJECTION_TRIES

        generatedValue = processMean + _
                         standardDeviation * RandomStandardNormal()

        If generatedValue >= lowerLimit And generatedValue <= upperLimit Then
            RandomTruncatedNormal = generatedValue
            Exit Function
        End If

    Next tries

    RandomTruncatedNormal = _
        MinimumValue(MaximumValue(generatedValue, lowerLimit), upperLimit)

End Function

' Round to the output decimals, then make sure rounding did not
' push the value outside the limits.
Private Function RoundWithinLimits( _
    ByVal value As Double, _
    ByVal lowerLimit As Double, _
    ByVal upperLimit As Double) As Double

    value = Round(value, OUTPUT_DECIMALS)

    If value < lowerLimit Then value = lowerLimit
    If value > upperLimit Then value = upperLimit

    RoundWithinLimits = value

End Function

' Reads one column block into a 1-based, one-dimensional array.
Private Function ReadColumn( _
    ByVal ws As Worksheet, _
    ByVal columnNumber As Long, _
    ByVal firstRow As Long, _
    ByVal numberOfRows As Long) As Variant

    Dim rawValues As Variant
    Dim columnValues() As Variant
    Dim i As Long

    ReDim columnValues(1 To numberOfRows)

    rawValues = ws.Range( _
        ws.Cells(firstRow, columnNumber), _
        ws.Cells(firstRow + numberOfRows - 1, columnNumber)).Value2

    If numberOfRows = 1 Then
        columnValues(1) = rawValues        'a single cell returns a scalar
    Else
        For i = 1 To numberOfRows
            columnValues(i) = rawValues(i, 1)
        Next i
    End If

    ReadColumn = columnValues

End Function

Private Function CleanName(ByVal cellValue As Variant) As String

    If IsError(cellValue) Then
        CleanName = vbNullString
    Else
        CleanName = Trim$(CStr(cellValue))
    End If

End Function

Private Sub MarkRowAsError( _
    ByRef results() As Variant, _
    ByVal rowIndex As Long, _
    ByVal numberOfParts As Long)

    Dim partNumber As Long

    For partNumber = 1 To numberOfParts
        results(rowIndex, partNumber) = CVErr(xlErrNA)
    Next partNumber

End Sub

Private Sub CopySeries( _
    ByRef source() As Double, _
    ByRef target() As Double, _
    ByVal numberOfParts As Long)

    Dim partNumber As Long

    For partNumber = 1 To numberOfParts
        target(partNumber) = source(partNumber)
    Next partNumber

End Sub

Private Sub CopyGroup( _
    ByRef sourceCoordinates() As Double, _
    ByRef sourcePositions() As Double, _
    ByRef targetCoordinates() As Double, _
    ByRef targetPositions() As Double, _
    ByVal axisCount As Long, _
    ByVal numberOfParts As Long)

    Dim axisNumber As Long
    Dim partNumber As Long

    For partNumber = 1 To numberOfParts

        For axisNumber = 1 To axisCount
            targetCoordinates(axisNumber, partNumber) = _
                sourceCoordinates(axisNumber, partNumber)
        Next axisNumber

        targetPositions(partNumber) = sourcePositions(partNumber)

    Next partNumber

End Sub

Private Function SelectColumnCell( _
    ByVal promptText As String, _
    ByVal dialogTitle As String) As Range

    Dim selectedRange As Range

    On Error Resume Next

    Set selectedRange = Application.InputBox( _
        prompt:=promptText, _
        Title:=dialogTitle, _
        Type:=8)

    On Error GoTo 0

    If selectedRange Is Nothing Then
        Set SelectColumnCell = Nothing
    Else
        Set SelectColumnCell = selectedRange.Cells(1, 1)
    End If

End Function

Private Function SelectRangeDialog( _
    ByVal promptText As String, _
    ByVal dialogTitle As String) As Range

    On Error Resume Next

    Set SelectRangeDialog = Application.InputBox( _
        prompt:=promptText, _
        Title:=dialogTitle, _
        Type:=8)

    On Error GoTo 0

End Function

Private Function GetPositiveNumber( _
    ByVal promptText As String, _
    ByVal dialogTitle As String, _
    ByVal defaultValue As Double) As Double

    Dim enteredValue As Variant

    enteredValue = Application.InputBox( _
        prompt:=promptText, _
        Title:=dialogTitle, _
        Default:=defaultValue, _
        Type:=1)

    If VarType(enteredValue) = vbBoolean Then
        GetPositiveNumber = 0                      'Cancel pressed
    ElseIf CDbl(enteredValue) > 0 Then
        GetPositiveNumber = CDbl(enteredValue)
    Else
        MsgBox "Enter a number greater than 0.", vbExclamation, dialogTitle
        GetPositiveNumber = 0
    End If

End Function

Private Function GetPercentageValue( _
    ByVal promptText As String, _
    ByVal dialogTitle As String, _
    ByVal defaultValue As Double) As Double

    Dim enteredValue As Variant

    enteredValue = Application.InputBox( _
        prompt:=promptText, _
        Title:=dialogTitle, _
        Default:=defaultValue, _
        Type:=1)

    If VarType(enteredValue) = vbBoolean Then

        GetPercentageValue = -1                    'Cancel pressed

    ElseIf CDbl(enteredValue) >= 0 And CDbl(enteredValue) < 100 Then

        GetPercentageValue = CDbl(enteredValue) / 100#

    Else

        MsgBox "Enter a value from 0 to 99.", vbExclamation, dialogTitle
        GetPercentageValue = -1

    End If

End Function

Private Function NumbersAreEqual( _
    ByVal value1 As Double, _
    ByVal value2 As Double) As Boolean

    NumbersAreEqual = Abs(value1 - value2) < 0.0000000001

End Function

Private Function MinimumValue( _
    ByVal value1 As Double, _
    ByVal value2 As Double) As Double

    If value1 < value2 Then
        MinimumValue = value1
    Else
        MinimumValue = value2
    End If

End Function

Private Function MaximumValue( _
    ByVal value1 As Double, _
    ByVal value2 As Double) As Double

    If value1 > value2 Then
        MaximumValue = value1
    Else
        MaximumValue = value2
    End If

End Function

