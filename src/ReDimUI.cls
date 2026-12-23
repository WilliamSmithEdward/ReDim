VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ReDimUI"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ReDim 1.1.1 (2026-09-29)
' https://github.com/WilliamSmithEdward/ReDim
'
' MIT License
'
' Copyright (c) 2026 William Smith
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in all
' copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
' SOFTWARE.

Option Explicit

' ReDim: a stateful UI framework for Excel worksheets, built on ROneCOne.
' One role-tagged class in the ROneCOne style. The predeclared instance is the
' factory and app registry; other roles are apps, components, themes, async
' ops, and jobs. ReDimHost.bas supplies the OnAction and SetTimer entry points
' that Excel can only route to a standard module.

Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" ( _
    ByRef counter As LongLong) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" ( _
    ByRef ticksPerSecond As LongLong) As Long
Private Type RdxScreenPoint
    pixelX As Long
    pixelY As Long
End Type

Private Declare PtrSafe Function GetCursorPos Lib "user32" ( _
    ByRef screenPoint As RdxScreenPoint) As Long
Private Declare PtrSafe Function GetDC Lib "user32" ( _
    ByVal windowHandle As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" ( _
    ByVal windowHandle As LongPtr, ByVal deviceContext As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" ( _
    ByVal deviceContext As LongPtr, ByVal capabilityIndex As Long) As Long
' Text measuring, for text that must fit before Office lays it out: a
' focused field's face, wrapped lines, tabs, cells, badges, and rows.
Private Type RdxTextExtent
    extentX As Long
    extentY As Long
End Type
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" ( _
    ByVal deviceContext As LongPtr) As LongPtr
Private Declare PtrSafe Function CreateFontW Lib "gdi32" ( _
    ByVal emHeight As Long, ByVal averageWidth As Long, ByVal escapementTenths As Long, _
    ByVal slantTenths As Long, ByVal weightValue As Long, ByVal italicFlag As Long, _
    ByVal underlineFlag As Long, ByVal strikeFlag As Long, ByVal charSetCode As Long, _
    ByVal outPrecisionCode As Long, ByVal clipPrecisionCode As Long, _
    ByVal qualityCode As Long, ByVal pitchFamilyCode As Long, _
    ByVal facePointer As LongPtr) As LongPtr
Private Declare PtrSafe Function SelectObject Lib "gdi32" ( _
    ByVal deviceContext As LongPtr, ByVal gdiObject As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" ( _
    ByVal gdiObject As LongPtr) As Long
Private Declare PtrSafe Function DeleteDC Lib "gdi32" ( _
    ByVal deviceContext As LongPtr) As Long
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" ( _
    ByVal deviceContext As LongPtr, ByVal textPointer As LongPtr, ByVal charCount As Long, _
    ByRef textExtent As RdxTextExtent) As Long
Private Declare PtrSafe Function GetGlyphIndicesW Lib "gdi32" ( _
    ByVal deviceContext As LongPtr, ByVal textPointer As LongPtr, ByVal charCount As Long, _
    ByVal glyphPointer As LongPtr, ByVal markFlags As Long) As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" ( _
    ByVal virtualKey As Long) As Integer
Private Declare PtrSafe Function GetCaretBlinkTime Lib "user32" () As Long
Private Declare PtrSafe Function GetDoubleClickTime Lib "user32" () As Long
Private Declare PtrSafe Function SystemParametersInfo Lib "user32" _
    Alias "SystemParametersInfoW" (ByVal actionCode As Long, _
    ByVal actionParam As Long, ByRef resultValue As Long, _
    ByVal profileFlags As Long) As Long
Private Declare PtrSafe Function OpenClipboard Lib "user32" ( _
    ByVal ownerWindow As LongPtr) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal pauseMs As Long)
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" ( _
    ByVal formatCode As Long) As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" ( _
    ByVal formatCode As Long) As LongPtr
Private Declare PtrSafe Function SetClipboardData Lib "user32" ( _
    ByVal formatCode As Long, ByVal memoryHandle As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" ( _
    ByVal allocFlags As Long, ByVal byteCount As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalFree Lib "kernel32" ( _
    ByVal memoryHandle As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" ( _
    ByVal memoryHandle As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" ( _
    ByVal memoryHandle As LongPtr) As Long
Private Declare PtrSafe Function lstrlenW Lib "kernel32" ( _
    ByVal textAddress As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByVal toAddress As LongPtr, ByVal fromAddress As LongPtr, _
    ByVal byteCount As LongPtr)
Private Declare PtrSafe Function RegGetValueW Lib "advapi32" ( _
    ByVal rootKey As LongPtr, ByVal subKeyPath As LongPtr, _
    ByVal entryName As LongPtr, ByVal typeFlags As Long, _
    ByVal typeOut As LongPtr, ByVal dataOut As LongPtr, _
    ByVal sizeOut As LongPtr) As Long

Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90
Private Const VK_LEFT_BUTTON As Long = 1
Private Const VK_RIGHT_BUTTON As Long = 2
Private Const SPI_GETCLIENTAREAANIMATION As Long = &H1042
Private Const SPI_GETKEYBOARDDELAY As Long = &H16
Private Const SPI_GETKEYBOARDSPEED As Long = &HA
Private Const CF_UNICODETEXT As Long = 13
Private Const GMEM_MOVEABLE_ZEROED As Long = &H42
Private Const REG_ROOT_USER As Long = &H80000001
Private Const REG_ROOT_MACHINE As Long = &H80000002
Private Const REG_TYPE_DWORD As Long = &H10
Private Const REG_TYPE_ANY As Long = &HFFFF&
' Apps that follow the Windows look compare it at most this often.
Private Const SYSTEM_LOOK_CHECK_MS As Long = 2000
' The command palette's parts; the mdl_ prefix keeps a click on them
' from ending the field's focus.
Private Const PALETTE_CARD_ID As String = "mdl_pal_card"
Private Const PALETTE_FIELD_ID As String = "mdl_pal_field"
' The workbook name that lists the keys ReDim has bound, as OnKey codes, so
' a reset of the project cannot leave a key bound with no record of it.
Private Const BOUND_KEYS_NAME As String = "rdm_bound_keys"
' The hidden workbook name that keeps an app's RebuildsWith macro, the
' app's id after it.
Private Const REBUILD_NAME_PREFIX As String = "rdm_rebuild_"

Private Const SHAPE_PREFIX As String = "rdm_"
Private Const PART_SEPARATOR As String = "__"
Private Const ERROR_BASE As Long = vbObjectError + 4200
Private Const ERROR_INVALID_ARGUMENT As Long = ERROR_BASE + 1
Private Const ERROR_INVALID_OPERATION As Long = ERROR_BASE + 2
Private Const ERROR_NOT_FOUND As Long = ERROR_BASE + 3
Private Const CLICK_DEBOUNCE_MS As Long = 150
Private Const UNMAPPABLE_POINTS As Double = -1E+18
' The em, in device units, the text measure builds its font at.
Private Const TEXT_MEASURE_EM As Long = 1000
' GetGlyphIndicesW's flag that marks a character the font lacks with
' MISSING_GLYPH.
Private Const GGI_MARK_NONEXISTING_GLYPHS As Long = 1
Private Const MISSING_GLYPH As Integer = -1
' Points a focused face line leaves free at its right, where the measure
' and Office's own layout can part by a little.
Private Const FACE_FIT_SLACK As Double = 3
' The corner radius, in points, a multi-line field keeps however tall it
' grows: a one-line field's. Office insets a rounded shape's words by
' 0.29 of its radius on every side, so a radius that grew with the field
' took the room its lines were counted in, and the last line went undrawn.
Private Const MULTILINE_CORNER As Double = 3.3
Private Const MULTILINE_TEXT_INSET As Double = MULTILINE_CORNER * 0.29289

Private Const ROLE_APP As Long = 1
Private Const ROLE_COMPONENT As Long = 2
Private Const ROLE_THEME As Long = 3
Private Const ROLE_ASYNC_OP As Long = 4
Private Const ROLE_JOB As Long = 5

Private Const KIND_BUTTON As Long = 1
Private Const KIND_LABEL As Long = 2
Private Const KIND_CARD As Long = 3
Private Const KIND_PROGRESS As Long = 4
Private Const KIND_SPINNER As Long = 5
Private Const KIND_TOGGLE As Long = 6
Private Const KIND_INPUT As Long = 10
Private Const KIND_TOAST As Long = 11
Private Const KIND_OVERLAY As Long = 12
Private Const KIND_SELECT As Long = 13
Private Const KIND_TICKBOX As Long = 14
Private Const KIND_RADIO As Long = 15
Private Const KIND_STEPPER As Long = 16
Private Const KIND_SLIDEBAR As Long = 17
Private Const KIND_COMBO As Long = 18
Private Const KIND_TRANSFER As Long = 19
Private Const KIND_CHECKLIST As Long = 20
Private Const KIND_IMAGE As Long = 21
Private Const KIND_SKELETON As Long = 22
Private Const KIND_TABS As Long = 23
Private Const KIND_DATE As Long = 24
Private Const KIND_TABLE As Long = 25
Private Const KIND_BADGE As Long = 26
Private Const KIND_STACK As Long = 27
Private Const KIND_EXPANDER As Long = 28
Private Const KIND_SPARKLINE As Long = 29

' Option rows a SelectBox or ComboBox drop list draws at once unless
' ListRows says otherwise; longer lists window behind pager rows.
Private Const DEFAULT_LIST_ROWS As Long = 8

' List rows open with a gutter for the check that marks the current or
' selected item: the glyph, a tab, then the item, aligned by a tab stop
' this many points in.
Private Const LIST_GUTTER As Double = 14
' Tooltips: the widest a tip grows before it wraps, the tallest control a
' tip sits clear below rather than under the pointer, and how far the
' pointer may drift, in points, and still count as resting.
Private Const TIP_MAX_WIDTH As Double = 240
Private Const TIP_BELOW_MAX_H As Double = 48
Private Const TIP_REST_SLOP As Double = 3

' Transfer paging arrows are square pointer targets of this many points,
' 24 pixels at 96 DPI: the WCAG 2.5.8 minimum target size.
Private Const PAGER_TARGET As Double = 18
' The least a radio group's or check list's row may take: a list whose
' rows would squeeze below it shows a window of rows instead.
Private Const LIST_ROW_MIN As Double = 18

' Toast size, in points: the width a toast keeps unless MinWidth and
' MaxWidth let it fit its words, the height of one line, the greatest
' height before the message ends in an ellipsis, and the gap between
' stacked toasts.
Private Const TOAST_WIDTH As Double = 240
Private Const TOAST_MIN_HEIGHT As Double = 40
Private Const TOAST_MAX_HEIGHT As Double = 160
Private Const TOAST_GAP As Double = 6
' The card's corner radius, and the inset it gives the words on each side.
Private Const TOAST_CORNER As Double = 8
Private Const TOAST_TEXT_INSET As Double = 2.35

' Transfer list layout, in points: the header over each panel, the move
' buttons between the panels and the gap around them, and a row.
Private Const TRANSFER_HEADER_H As Double = 18
Private Const TRANSFER_BUTTON_W As Double = 26
Private Const TRANSFER_BUTTON_H As Double = 22
Private Const TRANSFER_GAP As Double = 6
Private Const TRANSFER_ROW_H As Double = 20

' Date picker calendar layout, in points: a day cell, the padding inside
' the card, the month row and the weekday row, and the card they make.
Private Const CAL_CELL_W As Double = 26
Private Const CAL_CELL_H As Double = 22
Private Const CAL_PAD As Double = 6
Private Const CAL_HEAD_H As Double = 24
Private Const CAL_WEEK_H As Double = 16
Private Const CAL_WIDTH As Double = 194
Private Const CAL_DEPTH As Double = 184
' Calendar state slots after the card, header, arrows, and weekdays (1-5):
' the day marks, then one per week.
Private Const CAL_SLOT_HELD As Long = 6
Private Const CAL_SLOT_HOVER As Long = 7
Private Const CAL_SLOT_TODAY As Long = 8
Private Const CAL_SLOT_CURSOR As Long = 9
Private Const CAL_SLOT_WEEK1 As Long = 10
Private Const CAL_SLOTS As Long = 15
' The first and last days a VBA Date holds, 1 January 100 and 31 December
' 9999, as serials. The calendar's grid and keys reckon in serials and
' stop at these, since Date arithmetic past either end raises.
Private Const DAY_SERIAL_FIRST As Double = -657434#
Private Const DAY_SERIAL_LAST As Double = 2958465#

' Table cells keep this many points clear at each side of their text.
Private Const TABLE_CELL_PAD As Double = 6

' The dot on a sparkline's last value, in points; the line keeps half
' of it clear at every edge so the dot stays inside the rectangle.
Private Const SPARK_DOT As Double = 5

' The corner radius of a list row's hover and selection fill, a tab's
' hover fill, and an expander header's, in points.
Private Const ROW_CORNER As Double = 4

' How long after the release of a press off a field or open list the
' close waits for Excel to deliver a click to the control itself.
Private Const OFF_PRESS_GRACE_MS As Long = 120

' A gliding knob or tab bar keeps this share of its distance per 50 ms,
' so a glide across a switch settles in about 200 ms at any frame rate.
Private Const GLIDE_DECAY As Double = 0.4

' Sentinel for "the source could not be loaded"; contains characters no
' real path can, so it never collides with one.
Private Const IMAGE_MISSING As String = "?missing?"

' The words ReDim draws or announces on its own, by index. SetUIText
' replaces them by name; UI_TEXT_TABLE holds each name and default.
Private Const UI_NO_ROWS As Long = 1
Private Const UI_NO_ROWS_MATCH As Long = 2
Private Const UI_NO_ITEMS As Long = 3
Private Const UI_NO_MATCHES As Long = 4
Private Const UI_ROW_RANGE As Long = 5
Private Const UI_ROW_RANGE_EMPTY As Long = 6
Private Const UI_FILTER_NOTE As Long = 7
Private Const UI_SELECT_ALL As Long = 8
Private Const UI_SELECT_ALL_FILTERED As Long = 9
Private Const UI_AVAILABLE As Long = 10
Private Const UI_SELECTED As Long = 11
Private Const UI_PANEL_FILTERED As Long = 12
Private Const UI_MORE_ITEMS As Long = 13
Private Const UI_TYPE_COMMAND As Long = 14
Private Const UI_WORKING As Long = 15
Private Const UI_REQUIRED As Long = 16
Private Const UI_OK As Long = 17
Private Const UI_CANCEL As Long = 18
Private Const UI_COLUMN As Long = 19
Private Const UI_IMAGE_NOT_FOUND As Long = 20
Private Const UI_ALT_BUTTON As Long = 21
Private Const UI_ALT_BUSY As Long = 22
Private Const UI_ALT_PROGRESS As Long = 23
Private Const UI_ALT_SPINNER As Long = 24
Private Const UI_ALT_SWITCH_ON As Long = 25
Private Const UI_ALT_SWITCH_OFF As Long = 26
Private Const UI_ALT_EDIT_FIELD As Long = 27
Private Const UI_ALT_MASKED As Long = 28
Private Const UI_ALT_COMBO_BOX As Long = 29
Private Const UI_ALT_MENU_BUTTON As Long = 30
Private Const UI_ALT_DROP_DOWN As Long = 31
Private Const UI_ALT_CHECKED As Long = 32
Private Const UI_ALT_NOT_CHECKED As Long = 33
Private Const UI_ALT_RADIO_GROUP As Long = 34
Private Const UI_ALT_ITEM_SELECTED As Long = 35
Private Const UI_ALT_STEPPER As Long = 36
Private Const UI_ALT_SLIDER As Long = 37
Private Const UI_ALT_TRANSFER_LIST As Long = 38
Private Const UI_ALT_CHECK_LIST As Long = 39
Private Const UI_ALT_IMAGE As Long = 40
Private Const UI_ALT_LOADING As Long = 41
Private Const UI_ALT_EXPANDED As Long = 42
Private Const UI_ALT_COLLAPSED As Long = 43
Private Const UI_ALT_TABLE As Long = 44
Private Const UI_ALT_TABLE_ONE_ROW As Long = 45
Private Const UI_ALT_SORTED_ASCENDING As Long = 46
Private Const UI_ALT_SORTED_DESCENDING As Long = 47
Private Const UI_ALT_SHOWN As Long = 48
Private Const UI_ALT_DATE_PICKER As Long = 49
Private Const UI_ALT_TABS As Long = 50
Private Const UI_ALT_TAB_SELECTED As Long = 51
Private Const UI_ALT_UNAVAILABLE As Long = 52
Private Const UI_ALT_SPARKLINE As Long = 53
Private Const UI_ALT_SPARKLINE_EMPTY As Long = 54
Private Const UI_TEXT_COUNT As Long = 54

' Each UI text's name and English default, "name=words", in index
' order and joined by bars; EnsureUIWords splits it once. One constant
' rather than a Select Case: VBA pays for a procedure's first call by
' its size, and this table sits on every first draw.
Private Const UI_TEXT_TABLE As String = _
    "NoRows=No rows|NoRowsMatch=No rows match|NoItems=No items|NoMatches=No matches|" & _
    "RowRange={0}-{1} of {2}|RowRangeEmpty=0 of 0|FilterNote=Filter ""{0}"": {1}|" & _
    "SelectAll=Select all ({0}/{1})|SelectAllFiltered=Select all ""{0}"" ({1}/{2})|" & _
    "Available=Available|Selected=Selected|PanelFiltered={0} ""{1}"" ({2} of {3})|" & _
    "MoreItems={0} more|TypeCommand=Type a command|Working=Working...|" & _
    "Required=Required|OK=OK|Cancel=Cancel|Column=Column {0}|" & _
    "ImageNotFound=(image not found)|AltButton={0}, button|AltBusy=busy|" & _
    "AltProgress=Progress, {0} percent|AltSpinner=Busy|AltSwitchOn=Switch, on|" & _
    "AltSwitchOff=Switch, off|AltEditField=Edit field|AltMasked=masked|" & _
    "AltComboBox=Combo box|AltMenuButton={0}, menu button|AltDropDown=Drop-down, {0}|" & _
    "AltChecked={0}, checkbox, checked|AltNotChecked={0}, checkbox, not checked|" & _
    "AltRadioGroup=Radio group|AltItemSelected={0} selected|AltStepper=Stepper, {0}|" & _
    "AltSlider=Slider, {0}|AltTransferList=Transfer list|" & _
    "AltCheckList=Checklist, {0} of {1} checked|AltImage=Image|AltLoading=Loading|" & _
    "AltExpanded={0}, expander, expanded|AltCollapsed={0}, expander, collapsed|" & _
    "AltTable=Table, {0} rows|AltTableOneRow=Table, 1 row|" & _
    "AltSortedAscending=sorted by {0}, ascending|" & _
    "AltSortedDescending=sorted by {0}, descending|AltShown={0} shown|" & _
    "AltDatePicker=Date picker, {0}|AltTabs=Tabs|" & _
    "AltTabSelected={0} selected, tab {1} of {2}|AltUnavailable=unavailable|" & _
    "AltSparkline=Trend, {0} values, low {1}, high {2}, last {3}|" & _
    "AltSparklineEmpty=Trend, no values"

Private Const VARIANT_PRIMARY As Long = 0
Private Const VARIANT_SECONDARY As Long = 1
Private Const VARIANT_SUCCESS As Long = 2
Private Const VARIANT_DANGER As Long = 3
Private Const VARIANT_NEUTRAL As Long = 4
Private Const VARIANT_WARNING As Long = 5

Private Const REL_NONE As Long = 0
Private Const REL_BELOW As Long = 1
Private Const REL_RIGHT_OF As Long = 2
Private Const REDIM_VERSION As String = "1.1.1"

Private mRole As Long

' Factory fields (meaningful only on the predeclared instance).
Private mApps As Collection
Private mSenderApp As ReDimUI
Private mSenderComponent As ReDimUI
Private mSenderPartName As String
Private mAutoPumpOff As Boolean
Private mInPumpTick As Boolean
Private mLastTickPreciseMs As Double
Private mWorkDebtMs As Long
Private mWindows As Collection
Private mNavStack As Collection
Private mActiveWindowId As String
Private mFocusAppId As String
Private mFocusComponentId As String
' Set while focus moves from one field to another, so the outgoing
' field's blur leaves the OnKey bindings in place for the incoming one.
Private mFocusHandoff As Boolean
' Set when the hosting workbook starts to close: the pump is stopped and
' every key given back, but the apps stay, since the user can still
' cancel at Excel's save prompt. The next event from the workbook takes
' the keys and the pump back.
Private mCloseHeld As Boolean
' True while a forgotten app's RebuildsWith macro runs, so a click in it
' never starts another.
Private mRebuilding As Boolean
' Test seam: the next real tick treats the field-watch press edge as
' fired, so in-tick blur paths are testable without physical input.
Private mForcePressEdge As Boolean
' The Alt+letter chords bound for the active sheet's access keys.
Private mBoundAccessKeys As String
' The shortcut codes bound now, each followed by Chr$(1).
Private mBoundShortcuts As String
' Set once a control declares a shortcut; until then a refresh skips the
' pass over every control that shortcuts take.
Private mShortcutsDeclared As Boolean
' What BOUND_KEYS_NAME lists, as mBoundAccessKeys, Chr$(2), and
' mBoundShortcuts when it was written; empty while it lists nothing.
Private mRecordedKeys As String
' Test seam: a fixed pointer position, in sheet points, that stands in
' for the cursor until cleared.
Private mPointerOverridden As Boolean
Private mPointerX As Double
Private mPointerY As Double
' The override's left button, and the pointer as read once per pump
' frame: 0 not read yet this frame, 1 read, 2 unmappable.
Private mPointerButtonHeld As Boolean
Private mFramePointerState As Long
Private mFramePointerX As Double
Private mFramePointerY As Double
' The factory's text measure: a memory device context with the font last
' asked for selected into it, made at a large em so no advance rounds.
Private mMeasureDc As LongPtr
Private mMeasureFont As LongPtr
Private mMeasureFontKey As String
' The factory's line pitches Office gave each font, size, and weight.
Private mLinePitches As Collection
' The caret blink interval Windows reported when a field last took
' focus; 0 when the user turned blinking off.
Private mCaretBlinkMs As Long
' Motion preference: follow Windows (0), reduced (1), or full (2); and
' the Windows setting as last read, with when.
Private mMotionChoice As Long
Private mMotionOffWindows As Boolean
Private mMotionReadMs As LongLong
' The UI text table: each entry's name and the words it holds now.
Private mUITextNames() As String
Private mUIWords() As String
Private mUIWordsReady As Boolean
' Guarded-swallow observability: every silently trapped tick or key
' dispatch fault counts here, so tests can prove a run was clean.
Private mTickFaults As Long
' The Windows icon font, found once. The Windows look ThemeSystem reads,
' overridden as a test seam (0 reads Windows, 1 light, 2 dark) with its
' accent (-1 for none), and when the apps that follow it last compared.
Private mIconFontName As String
Private mSystemLookOverride As Long
Private mSystemAccentOverride As Long
Private mSystemLookCheckedMs As LongLong
Private WithEvents mExcelApp As Excel.Application
Attribute mExcelApp.VB_VarHelpID = -1

' App fields.
Private mAppId As String
Private mSheet As Worksheet
Private mComponents As Collection
Private mComponentOrder As Collection
' The components a pump frame can have work for (spinners, toasts,
' sliders, text fields), so frames skip the rest; rebuilt lazily after
' components come or go.
Private mTickables As Collection
Private mTickablesStale As Boolean
' Set once the app has a SelectBox, ComboBox, MenuButton, or DatePicker,
' the controls whose list or calendar a flush may paint all at once.
Private mDropControls As Boolean
Private mStateValues As Collection
' The state keys in the order they were first set; a Collection keeps
' no key list of its own.
Private mStateKeys As Collection
' Whether the app's sheet held none of its shapes when it mounted, and
' the shape names it has drawn since. On such a sheet a name it never
' drew cannot exist, so the lookup that would miss is skipped: a missed
' Shapes(name) scans the whole sheet and raises, 0.1 ms at 100 shapes
' and 0.8 ms at 1,000.
Private mSurfaceFresh As Boolean
Private mDrawnShapes As Collection
Private mStateHandlers As Collection
Private mDirtyIds As Collection
Private mBatchDepth As Long
Private mRendered As Boolean
Private mTheme As ReDimUI
' The theme revision the last Render drew every control in.
Private mDrawnThemeRevision As Long
Private mAsyncOps As Collection
Private mJobs As Collection
Private mErrorHandlerProc As String
Private mToastCounter As Long
' The button Enter clicks when focus is on a control that does not use
' Enter itself, and the control that held focus when a modal opened.
Private mDefaultButtonId As String
Private mFocusBeforeModal As String
' Confirms asked for while a dialog waited, each shown in its turn, and
' what the dialog up now asks.
Private mModalQueue As Collection
Private mModalShowing As Variant
' The controls placed Below or RightOf each control, by the id of the one
' placed against: a list of ids each.
Private mPlacedAgainst As Collection
' Anchors whose dependents wait to draw, taken in turn by the one call
' already drawing dependents, so a long chain never nests one draw in
' the next.
Private mReapplyQueue As Collection
Private mReapplying As Boolean
' Counts the changes NotifyDirty hears of: a control resolved since the
' last one stands where it resolved.
Private mGeometryPass As Long
' Shapes the app has made, so a draw that made any under a waiting dialog
' can put the dialog back on top.
Private mShapesMade As Long
Private mFieldPrevButtonDown As Boolean
Private mToastTrayAnchor As String
Private mToastRailLeft As Double
Private mToastRailTop As Double
Private mToastRailStored As Boolean
' Set when a toast's height changed during a flush; the tray restacks
' once the flush ends.
Private mToastRestackPending As Boolean
Private mHotKeys As Collection
Private mSurfaceProtected As Boolean
' The selection rule ProtectSurface set, and whether it waits for a window.
Private mSelectionRule As XlEnableSelection
Private mSelectionRulePending As Boolean
Private mIsWindow As Boolean
Private mOnShowProc As String
Private mOnHideProc As String
Private mCanvasPrepared As Boolean
Private mCanvasPainted As Boolean
Private mWindowTitle As String
Private mHasNavBar As Boolean
Private mNavBarLeft As Double
Private mNavBarTop As Double
Private mNavBarTabWidth As Double
Private mNavBarTabHeight As Double
' Whether a focused control that is not a text field wears the ring.
Private mFocusRings As Boolean
' Whether the app follows the Windows look, and the look it last took.
Private mFollowSystem As Boolean
Private mAppliedSystemLook As String
' Stacks whose members' flow changed during a flush, laid out again when
' the flush ends.
Private mPendingReflows As Collection
' The command palette: whether it is on, what each entry it lists runs,
' and the control that had the keys when it opened.
Private mPaletteOn As Boolean
Private mPaletteKey As String
' Set while Confirm or the palette draws its parts, whose ids start
' "mdl_"; an app cannot make a component with such an id itself.
Private mDrawingChrome As Boolean
Private mPaletteActions As Collection
Private mFocusBeforePalette As String

' Component fields.
Private mComponentId As String
Private mOwnerAppId As String
Private mKind As Long
Private mAnchor As String
Private mLeft As Double
Private mTop As Double
Private mWidth As Double
Private mHeight As Double
Private mText As String
Private mBusyText As String
Private mBusyTextGiven As Boolean
Private mStyleVariant As Long
' Set once a variant builder ran; a toast reads its tone only then.
Private mVariantChosen As Boolean
Private mFillColor As Long
Private mTextColor As Long
Private mFontSize As Double
Private mFontBold As Boolean
Private mVisible As Boolean
Private mEnabled As Boolean
Private mBusy As Boolean
Private mValue As Double
Private mChecked As Boolean
Private mClickProc As String
Private mAsyncClickProc As String
Private mNavTargetId As String
Private mBindTextKey As String
Private mBindTextFormat As String
Private mBindValueKey As String
Private mBindVisibleKey As String
Private mBindVisibleInvert As Boolean
Private mBindEnabledKey As String
Private mBindEnabledInvert As Boolean
Private mWritesToKey As String
' Any value the caller attaches to a control, op, or job, read back from
' ReDimUI.Sender so one handler can serve several of them.
Private mTag As Variant
Private mLastClickMs As LongLong
Private mExpiresAtMs As LongLong
Private mToastActionLabel As String
Private mToastActionProc As String
' The action button's border, -1 for the theme's accent.
Private mToastActionBorder As Long
' A toast's size limits (0 for the defaults) and the tray top its stack
' measures from.
Private mToastMinWidth As Double
Private mToastMaxWidth As Double
Private mToastMaxHeight As Double
' The card's words were cut to fit MaxHeight, so they show less than the
' message holds.
Private mToastTextCut As Boolean
' The card was fitted while its sheet was behind another, with no window
' to fit to, and fits again once its sheet is in front.
Private mToastFitBlind As Boolean
Private mToastOriginTop As Double
Private mSlideRemaining As Double
Private mToastExiting As Boolean
Private mExitRemaining As Double
' The countdown a toast keeps while the pointer rests on it; 0 when free.
Private mToastHeldMs As LongLong
' Pointer effects, per app: whether hover and press looks draw, the
' control and part under the pointer and when the pointer got there,
' the press look shown, where the left button went down, and the last
' pointer position, which tells a moving pointer from a resting one.
Private mPointerEffects As Boolean
Private mHoverTargetId As String
Private mHoverTargetPart As String
Private mHoverPressedShown As Boolean
Private mPressTargetId As String
Private mPressTargetPart As String
Private mHoverPrevDown As Boolean
Private mHoverPointX As Double
Private mHoverPointY As Double
' A control's own pointer look: hovered, the part hovered, and pressed;
' and the transfer button or arrow tinted for it.
Private mHovered As Boolean
Private mHoveredPart As String
Private mHoverPressed As Boolean
Private mAppliedPartTint As String
' Tooltips: a control's note for a resting pointer and its note while
' disabled; per app, whether any control has one, the control the
' tooltip delay runs for and since when, the control showing one, and
' whether a press put tooltips away until the pointer leaves.
Private mTooltip As String
Private mDisabledReason As String
Private mHasTooltips As Boolean
Private mTipTargetId As String
Private mTipSinceMs As LongLong
Private mTipShownId As String
' The words the shown tip was drawn with, to catch a change of words.
Private mTipShownText As String
Private mTipSuppressed As Boolean
' Where the pointer came to rest, and the shown tip's edges, in points.
Private mTipRestX As Double
Private mTipRestY As Double
Private mTipLeft As Double
Private mTipTop As Double
Private mTipRight As Double
Private mTipBottom As Double
' Hold-to-repeat, per app: the control and part a held press repeats,
' when the next repeat is due, how many ran, and the button last frame;
' per control, the value a hold started from and the release click it
' swallows.
Private mHoldId As String
Private mHoldPart As String
Private mHoldNextMs As LongLong
Private mHoldRepeats As Long
Private mHoldPrevDown As Boolean
Private mHoldValueAtStart As Double
Private mHoldSuppressUntilMs As LongLong
' Transfer gestures: the last row click, which tells a double click; a
' press-drag from a row, its panel (0 left, 1 right) and item, what it
' became (1 a range selection, 2 a drag onto the other panel), and the
' button last frame; and the panel drawn as the drop target (1 left,
' 2 right, 0 none).
Private mLastRowClickMs As LongLong
Private mLastRowClickPart As String
Private mRowDragOn As Boolean
Private mRowDragPanel As Long
Private mRowDragFrom As Long
Private mRowDragMode As Long
Private mRowDragPrevDown As Boolean
Private mDropPanel As Long
Private mAppliedDropPanel As Long
' Transfer reorder: whether the chosen panel shows its up and down
' arrows, and the signature they were drawn with.
Private mReorderable As Boolean
Private mAppliedReorderSig As String
' Type-to-filter while a transfer or check list has the keys. A list's
' panels are numbered 0 (the items; a check list has only this one) and
' 1 (a transfer list's chosen side). Each panel's filter; a counter every
' item change bumps; and the item numbers each filtered panel shows,
' with the key they were read under (two arrays, since VBA copies an
' array it hands around).
Private mPanelFilter(0 To 1) As String
Private mItemsVersion As Long
Private mShownLeft() As Long
Private mShownRight() As Long
Private mShownCount(0 To 1) As Long
Private mShownKey(0 To 1) As String
Private mItems As Collection
' Transfer list: the right-hand (chosen) side and its selections. mItems
' carries the left-hand (available) side, so the item APIs work unchanged.
' Selections are sets of row indices: Excel reserves Ctrl+click on macro
' shapes for selecting the shape itself (the macro never runs), so rows
' multi-select by plain click-to-toggle instead of a modifier.
Private mChosenItems As Collection
Private mPanelSel(0 To 1) As Collection
' Checkbox list: the set of checked row indices, and whether the
' select-all header row renders (on by default).
Private mCheckedSet As Collection
' Item values by item text, for items that carry one: WritesTo writes
' the value and ItemValueAt reads it. Keyed by text, without case, so a
' value follows its item between transfer panels.
Private mItemValueMap As Collection
' SelectBox items that cannot be picked: disabled ones and group
' headers, as sets of item numbers that inserts and removals keep in
' step.
Private mDisabledItems As Collection
Private mGroupHeaders As Collection
Private mSelectAllRow As Boolean
' Image control: the source file path, its optional state binding, and
' the last source actually painted (so files load once, not per flush).
Private mImageSource As String
Private mBindSourceKey As String
Private mAppliedImageSource As String
' Multi-line float TextInput: Enter inserts a newline instead of
' committing; Tab, Ctrl+Enter, and clicking away commit.
Private mMultiLine As Boolean
' Diff caches for the typing hot path: the float focus ring state and
' the drop list signature last painted, plus the composite repaint
' signatures for the transfer list and checkbox list.
Private mAppliedFocusRing As Boolean
Private mAppliedListSig As String
Private mAppliedTransferSig As String
Private mAppliedCheckSig As String
Private mAppliedProgressSig As String
' Composite part signatures: the kind's extra parts (tick box, knob,
' radio rows, stepper, slider, drop-list caret), drop-list rows, pagers
' (a table's paging arrows too), and empty row, check-list rows, tabs,
' transfer headers, rows, and scrollers.
' A part is rewritten only when its signature changes. Render forgets
' the extras signature; a recreated main shape forgets them all.
Private mAppliedExtrasSig As String
Private mAppliedRowStates() As String
Private mAppliedPagerUpSig As String
Private mAppliedPagerDownSig As String
Private mAppliedEmptyRowSig As String
Private mAppliedCheckHeaderSig As String
Private mAppliedHeaderLeftSig As String
Private mAppliedHeaderRightSig As String
Private mAppliedLeftRowStates() As String
Private mAppliedRightRowStates() As String
Private mAppliedScrollLeftSig As String
Private mAppliedScrollRightSig As String
Private mAppliedCellLook As String
' A cell-backed field hidden keeps its cell's number format here while
' the cell hides its words.
Private mCellFormatBeforeHide As Variant
Private mCellWordsHidden As Boolean
' AltText's override of the generated description, and the description
' last written to the shape.
Private mAltText As String
Private mAppliedAltText As String
' The caret index: characters before the caret, 0 through Len(mText).
Private mCaretPos As Long
' The selection runs from this anchor to the caret; equal means none.
Private mSelAnchor As Long
' Undo and redo snapshots (text, caret, anchor) for the focus session,
' and the kind and time of the last edit, which group typing.
Private mUndoStack As Collection
Private mRedoStack As Collection
Private mLastEditKind As String
Private mLastEditMs As LongLong
' The focused face's characters mapped to the text characters they show
' (0 for the insertion bar, ellipses, and completion letters).
Private mFaceMap() As Long
Private mFaceLength As Long
' Selection marks painted on the face now, and whether the face has ever
' carried a highlight, which Excel cannot take off again.
Private mMarksPainted As Boolean
Private mHighlightTouched As Boolean
' The last click in the field and where it put the caret, which tell a
' double click from two single ones.
Private mLastFieldClickMs As LongLong
Private mLastFieldClickPos As Long
' Field rules: the placeholder, the OnInput handler and its debounce with
' the time a pending call falls due, Numeric's allowances, MaxLength, and
' Validates' check with its current message; once a message shows, every
' edit rechecks until the text passes.
Private mPlaceholder As String
Private mInputProc As String
Private mDebounceMs As Long
Private mInputDueMs As LongLong
' The text OnInput last told of, or the text at focus before it has.
Private mInputReported As String
' WritesLive: the key takes the typing once it pauses this long, and the
' text last written so, or the text at focus before any is.
Private mWritesLive As Boolean
Private mLiveWriteMs As Long
Private mLiveDueMs As LongLong
Private mLiveWritten As String
Private mNumeric As Boolean
Private mNumericDecimal As Boolean
Private mNumericNegative As Boolean
Private mMaxLength As Long
Private mValidateProc As String
Private mValidationError As String
Private mValidationLive As Boolean
Private mAppliedErrorBorder As Boolean
Private mAppliedMessageSig As String
Private mAppliedCountSig As String
' Field adornments: a caption above the control, a hint below it (a
' message takes its place), a required mark with the message an empty
' commit shows, and an error set from outside; with the signatures the
' parts were drawn with.
Private mCaptionText As String
Private mHintText As String
Private mRequired As Boolean
Private mRequiredMessage As String
Private mErrorText As String
Private mAppliedCaptionSig As String
Private mAppliedHintSig As String
' Skeleton: the text lines it stands in for (0 draws one block), the
' time into its pulse, and the pulse step drawn.
Private mSkeletonLines As Long
Private mPulseMs As Double
Private mAppliedPulseStep As Long
' Tabs: each tab's right edge as drawn, measured from the control's
' left, for the pointer; and the tab its panels were last shown for
' (-2 before the first sync).
Private mTabRights() As Double
Private mAppliedPanelTab As Long
' A component on a Tabs panel: the Tabs control and the tab it belongs
' to, whether that tab hides it now, and the visibility it has apart
' from the tab, which Visible and BindVisible set while it is hidden.
Private mTabOwnerId As String
Private mTabNumber As Long
Private mTabShut As Boolean
Private mVisibleBeforeTab As Boolean
' Date picker: the month its calendar shows (the first of it), the day
' the keys have reached, the earliest and latest days it picks (0 for
' an open side), and the face's Format$ pattern (empty for the system's
' short date). The date itself is mValue, 0 while none is picked.
Private mCalendarMonth As Date
Private mCalendarCursor As Date
Private mDateEarliest As Date
Private mDateLatest As Date
Private mDateFormat As String
' Table: cells by column, then row, so rows can grow; each column's
' header, Format$ pattern, asked width (0 fits the content), and whether
' it holds numbers; the columns and rows held and a count of data
' changes; the order rows show in, as source row numbers, and whether it
' is current; the column sorted by (0 for the source order) and its
' direction; the rows scrolled past the top; and what the last draw
' laid out: each column's right edge from the table's left, with the
' key it was measured under, the row pitch, the row slots, whether the
' footer shows, and each part's look.
Private mTableCells() As Variant
Private mTableHeads() As String
Private mColumnFormats() As String
Private mColumnPoints() As Double
Private mColumnNumeric() As Boolean
Private mTableCols As Long
Private mTableRows As Long
Private mTableVersion As Long
Private mTableOrder() As Long
Private mTableOrderCurrent As Boolean
Private mSortColumn As Long
Private mSortDescending As Boolean
Private mTableOffset As Long
Private mColumnEdges() As Double
Private mColumnLayoutKey As String
' Each data row's cells as cut to their columns, by row number, for the
' column layout and font in mFittedRowsKey, so a redraw that only moves
' the selection or the page measures nothing again.
Private mFittedRows As Collection
Private mFittedRowsKey As String
Private mTableRowPitch As Double
Private mTableSlots As Long
Private mTableFooterOn As Boolean
Private mAppliedTableRowStates() As String
Private mAppliedTableHeadStates() As String
Private mAppliedTableFootSig As String
Private mAppliedTableColsDrawn As Long
Private mAppliedTableSlotsDrawn As Long
' A table's typed filter, the rows it shows under it in order (source
' row numbers) with the key they were found under, a count of order
' rebuilds, the empty row's words, and the handler a row's double
' click or Enter runs.
Private mTableFilter As String
' Filters bound to state keys: the key a search reads, and each column
' filter as Array(column, key, the word that lifts it); what they hold as
' the table last read them, the search's words and each column's accepted
' words, with a key of it all for the rows shown.
Private mFilterByKey As String
Private mColumnFilters As Collection
Private mBoundSearch As String
Private mBoundColumns As Collection
Private mBoundFilterSig As String
Private mTableShown() As Long
Private mTableShownCount As Long
Private mTableShownKey As String
Private mTableOrderGen As Long
Private mTableEmptyText As String
Private mRowOpenProc As String
' A float TextInput that shows dots for its characters.
Private mMasked As Boolean
' A press judged off the focused control, waiting for its release, and
' when the release was seen; the same for an open list's watch, kept apart
' so that neither watch takes a press the other needs, and a press one
' recorded does not outlive the focus or the list that watched for it.
Private mOffPressPending As Boolean
Private mOffPressUpMs As LongLong
Private mListPressPending As Boolean
Private mListPressUpMs As LongLong
' A part gliding to its place, a switch's knob or a tab strip's bar: the
' part, where it is headed, and how far it still is from there, which
' the frames close. The state and tab it last glided from.
Private mGlidePart As String
Private mGlideTargetLeft As Double
Private mGlideTargetWidth As Double
Private mGlideGapLeft As Double
Private mGlideGapWidth As Double
Private mAppliedGlideBase As String
Private mAppliedIndicatorTab As Long
' A sparkline's numbers, a count of their changes, and the state its
' line and dot were drawn for.
Private mSparkValues() As Double
Private mSparkCount As Long
Private mSparkVersion As Long
Private mAppliedSparkSig As String
' An icon before the control's text: its name, its character, and the
' character the text was last styled with.
Private mIconName As String
Private mIconGlyph As String
Private mAppliedIconGlyph As String
' A count or note in a pill on the control's top-right corner, and the
' signature it was drawn with.
Private mBadgeText As String
Private mAppliedBadgeSig As String
' A Toggle's caption part as last drawn, empty while it has none, and
' the room it takes right of the switch, which a stack counts.
Private mAppliedToggleCaptionSig As String
Private mToggleCaptionRoom As Double
' A control that follows its WritesTo key takes the key's value at its
' next draw: set when code writes the key and when the app renders, and
' left clear when the control's own write is what changed it. It stays
' set while the control cannot take the value yet (a field being typed
' in, an item not loaded), so the control catches up later.
Private mFollowPending As Boolean
' A one-line face whose text was cut to fit with an ellipsis, and the
' width it was fitted at.
Private mFaceTrimmed As Boolean
Private mAppliedFitWidth As Double
' A transfer list's move buttons' inks as last written: which of them
' has something to move.
Private mAppliedMoveInkSig As String
' A windowed radio group's or check list's paging arrows as last drawn,
' empty while it has none. Its window's first row is mListOffset.
Private mAppliedRowScrollSig As String
' Stack: its members in the order they joined, the gap between them, the
' padding inside it, whether they run across instead of down, and whether
' they take its width; a count of flow changes, and the layout last
' made from them with the count, place, and width it was made under;
' and whether the stack was shown when its members last applied.
Private mStackMembers As Collection
Private mStackGap As Double
Private mStackPadding As Double
Private mStackAcross As Boolean
Private mStackStretch As Boolean
' A member's own width while a stretching stack widens it.
Private mOwnWidth As Double
Private mStretched As Boolean
Private mStackGen As Long
Private mStackLaidGen As Long
Private mStackLaidLeft As Double
Private mStackLaidTop As Double
Private mStackLaidWidth As Double
Private mStackLaidHeight As Double
Private mStackSlotIds() As String
Private mStackSlotLefts() As Double
Private mStackSlotTops() As Double
Private mStackSlotSpans() As Double
Private mStackSlotCount As Long
Private mAppliedStackShown As Boolean
Private mStackAutoWidth As Boolean
' A control in a stack: the stack, and the flow it last took there.
Private mStackId As String
Private mAppliedFlowSig As String
' Commands: a MenuButton's rows, or an app's palette entries. Whether a
' select is a menu, each command's handler and icon by its text, the
' texts in the order they came (apps), and the command run last.
Private mIsMenu As Boolean
Private mCommandProcs As Collection
Private mCommandIcons As Collection
Private mCommandOrder As Collection
Private mLastCommand As String
' AutoGrow: the line cap (0 for off) and how far the field has grown past
' the height it was given; the geometry setters start that over.
Private mAutoGrowLines As Long
Private mGrowAdded As Double
' Combo assists: commits limited to the items, where the face shows the
' completion letters, and where they were painted last.
Private mRestrictToItems As Boolean
Private mGhostFaceStart As Long
Private mGhostFaceLength As Long
Private mAppliedGhostKey As String
' Windowed long lists: a SelectBox or ComboBox drop list shows at most
' mListRows of mListMatches (item indexes in list order) from
' mListOffset, with mListHighlight as the combo's keyboard cursor
' (1-based into the matches, 0 for none). A pristine combo list is
' unfiltered while its text names an item, until the user edits it.
' Transfer panels scroll through per-side offsets.
Private mListRows As Long
Private mListMatches As Collection
Private mListMatchesFilter As String
' A Filterable SelectBox or MenuButton: typing filters its open list, and
' the letters typed so far, which the face shows while the list is open.
Private mFilterable As Boolean
Private mSelectFilter As String
' Set when the list opened upward for want of room below the face.
Private mListFlipped As Boolean
' An open list's rows run as wide as its widest row needs; 0 while the
' rows take the face's span. The fit holds for the rows paged into view
' and the face's place and width when it was made.
Private mListLeft As Double
Private mListWidth As Double
Private mListFitOffset As Long
Private mListFitFace As String
' The filter and the items the list was fitted under; typing that brings
' longer rows into view fits it again, and so do items that change while
' it is open, as a load can bring them.
Private mListFitFilter As String
' Items as a String array (1-based), rebuilt by one For Each after any
' change: a VBA Collection read by index walks the list, so loops that
' indexed mItems went quadratic on long lists.
Private mItemTexts() As String
Private mItemTextsCurrent As Boolean
Private mFilterPristine As Boolean
Private mListOffset As Long
Private mListHighlight As Long
Private mPanelOffset(0 To 1) As Long
Private mPanelCaption(0 To 1) As String
Private mAppliedPanelRows(0 To 1) As Long
Private mSliderMin As Long
Private mSliderMax As Long
Private mSliderStep As Long
Private mCloseModalOnClick As Boolean
Private mSelectOpen As Boolean
Private mAppliedOptionCount As Long
Private mSlideTracking As Boolean
Private mSlidePrevButtonDown As Boolean
Private mSlideValueAtEngage As Double
Private mSlideSuppressUntilMs As LongLong
' Whether the slider's value bubble is drawn.
Private mAppliedBubble As Boolean
Private mFieldTextAtFocus As String
' The check's verdict when focus arrived, which Esc puts back with the
' text, so a failing text restored reads as failing.
Private mErrorAtFocus As String
Private mErrorLiveAtFocus As Boolean
Private mFieldSelAtFocus As String
' The grid selection an open list's watch compares against; empty until
' the watch's first frame records it.
Private mListSelAtOpen As String
' Tab order: 0 follows creation order, positive values come first in
' ascending order, and -1 leaves the control out of Tab (Focus still
' reaches it).
Private mTabIndex As Long
' The row a focused check list or transfer list's arrow keys have
' reached (1-based; 0 is a check list's select-all header), and for a
' transfer list the panel it is in (0 available, 1 chosen).
Private mKeyRow As Long
Private mKeyPanel As Long
Private mKeyCursorSet As Boolean
' Type-ahead in a focused select: the prefix typed so far and when its
' last letter landed; a second's pause starts a new prefix.
Private mTypeAhead As String
Private mTypeAheadMs As LongLong
Private mAppliedRingSig As String
Private mAppliedKeyCursorSig As String
' AccessKey's letter or digit (lower case) and the one last underlined.
Private mAccessKey As String
Private mAppliedAccessKey As String
' The keyboard shortcut that clicks the control, as an OnKey code.
Private mShortcut As String
' Clearable: a float field shows a clear button while it holds text.
Private mClearable As Boolean
Private mAppliedClearSig As String
Private mCaretOn As Boolean
Private mCaretAccumMs As Long
Private mRelMode As Long
Private mRelTargetId As String
Private mRelGap As Double
Private mGeometryResolving As Boolean
' The app's geometry pass the control last resolved its place in.
Private mResolvedPass As Long

' Applied-property cache. Empty until the first Apply so adopted shapes are
' fully restyled exactly once. Geometry is deliberately absent: it diffs
' against the live shape so manual drags are corrected.
Private mAppliedValid As Boolean
' The cache is void only because the theme changed: the shape's look is
' restyled, while its words, margins, visibility, click, and alternative
' text, which no theme sets, stand as drawn.
Private mThemeOnly As Boolean
' Whether the last full draw left the control showing, and, for a
' composite hidden all at once, the shapes that showed when it hid.
Private mDrawnVisible As Boolean
Private mSwept As Boolean
Private mSweptShown As Collection
Private mAppliedThemeRevision As Long
' The bounds the control last drew at, which Below and RightOf placements
' read; empty until its first draw.
Private mAppliedBoundsKey As String
Private mAppliedText As String
Private mAppliedFill As Long
Private mAppliedTextColor As Long
Private mAppliedFontSize As Double
Private mAppliedFontBold As Boolean
Private mAppliedVisible As Boolean
Private mAppliedOnAction As String
Private mAppliedChecked As Boolean

' Async op fields.
Private mOpTask As ROneCOne
Private mOpCts As ROneCOne
Private mOpRunsProc As String
Private mOpDisableIds As Collection
Private mOpSpinnerId As String
' The control whose click started an OnClickAsync op, Sender to its body.
Private mOpSenderId As String
Private mOpDoneProc As String
Private mOpFailProc As String
Private mOpCancelProc As String
Private mOpStatusKey As String
Private mOpRunning As Boolean
Private mOpLastError As String

' Job fields.
Private mJobStepProc As String
Private mJobBudgetMs As Long
Private mJobBudgetExplicit As Boolean
Private mJobLastBudgetMs As Long
Private mJobPaceMs As Long
Private mJobLastStepMs As LongLong
Private mJobDoneProc As String
Private mJobFailProc As String
Private mJobCancelProc As String
Private mJobRunning As Boolean
Private mJobCancelRequested As Boolean

' Theme fields.
Private mThemePrimary As Long
Private mThemeOnPrimary As Long
Private mThemeSurface As Long
Private mThemeOnSurface As Long
Private mThemeMuted As Long
Private mThemeOnMuted As Long
Private mThemeSuccess As Long
Private mThemeDanger As Long
Private mThemeBorder As Long
Private mThemeCanvas As Long
Private mThemeFontName As String
Private mThemeFontSize As Double
' How far PointerEffects moves a fill toward its ink, in percent: while
' the pointer is on it, and while it is pressed.
Private mThemeHoverTint As Double
Private mThemePressTint As Double
' The look's number, which draw keys compare where they compared the
' theme's address: one per look, so every theme whose tokens all match
' shares it, and a new one when a With builder makes a look the factory
' has not seen. The factory counts them out and keeps each look's number.
Private mThemeRevision As Long
Private mThemeRevisionsIssued As Long
Private mLookRevisions As Collection

' =====================================================================
' Factory surface
' =====================================================================

Public Function Mount( _
    ByVal hostSheet As Worksheet, _
    ByVal targetAppId As String _
) As ReDimUI
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        Set Mount = ReDimUI.Mount(hostSheet, targetAppId)
        Exit Function
    End If
    RequireIdentifier targetAppId, False, "Mount", "appId"
    If hostSheet Is Nothing Then
        RaiseError ERROR_INVALID_ARGUMENT, "Mount", "Mount requires a worksheet."
    End If
    EnsureFactory
    If mExcelApp Is Nothing Then Set mExcelApp = Application
    Set appValue = FindKeyed(mApps, targetAppId)
    If appValue Is Nothing Then
        Set appValue = New ReDimUI
        appValue.ConfigureApp targetAppId, hostSheet
        mApps.Add appValue, targetAppId
    Else
        appValue.RebindSheet hostSheet
    End If
    Set Mount = appValue
End Function

' Cell edits reach cell-backed TextInput components here, and closing the
' hosting workbook tears the pump down before its TIMERPROC goes stale.
' The sheet, selection, and activation events hold the pump while they
' run, as a click does, and bring back a pump paused while the VBA
' editor was active.
Private Sub mExcelApp_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim appValue As ReDimUI

    RdxHoldPump
    On Error Resume Next
    For Each appValue In mApps
        If appValue.Sheet Is Sh Then appValue.HandleSheetChange Target
    Next appValue
    On Error GoTo 0
    RdxReleasePump
End Sub

' BeforeClose comes before Excel's save prompt, where the user may still
' cancel, so the apps stay mounted: the pump stops and every key goes
' back to Excel before this code can unload, and a cancelled close takes
' them back at the workbook's next event (ResumeAfterClose).
Private Sub mExcelApp_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    If Wb Is ThisWorkbook Then HoldForClose
End Sub

Friend Sub HoldForClose()
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        ReDimUI.HoldForClose
        Exit Sub
    End If
    EnsureFactory
    RdxStopPump
    ' A field being typed in commits, as a click elsewhere would; cleared
    ' without it, the text stayed on the field with WritesTo and OnChange
    ' never told, and a cancelled close focused it again from there.
    On Error Resume Next
    EndKeyboardFocus
    On Error GoTo 0
    ClearKeyboardFocus
    mCloseHeld = True
    ' No key stays bound through a close: a protected surface in front
    ' kept the typing keys when focus went.
    RdxReleaseKeys
    On Error Resume Next
    For Each appValue In mApps
        appValue.HoldAppForClose True
    Next appValue
    On Error GoTo 0
    ' With the close held, no app wants a key: every access key and
    ' shortcut goes back, and the text measure lets its handles go.
    RefreshAccessKeys
    ReleaseRecordedKeys
    ReleaseTextMeasure
End Sub

' The workbook is still open after a close began: the user cancelled at
' the save prompt. Its apps take their keys, and the pump its work, back.
Private Sub ResumeAfterClose()
    Dim appValue As ReDimUI

    If Not mCloseHeld Then Exit Sub
    mCloseHeld = False
    On Error Resume Next
    For Each appValue In mApps
        appValue.HoldAppForClose False
    Next appValue
    On Error GoTo 0
    RefreshAccessKeys
    SyncSurfaceKeys
    If HasPendingWork() Then RequestPump
End Sub

' Access-key chords follow the sheet in front.
' A sheet coming back to the front re-arms the pump for the watches that
' need it there: a slider's press watch, pointer effects. The pump stops
' itself while no app has work, and leaving the sheet takes theirs.
' While a close is held these wait: Excel can bring the closing workbook
' forward for its save prompt, and binding keys or arming the pump then
' would outlive the code.
Private Sub mExcelApp_SheetActivate(ByVal Sh As Object)
    SheetCameForward
End Sub

Private Sub mExcelApp_WorkbookActivate(ByVal Wb As Workbook)
    SheetCameForward
End Sub

Private Sub SheetCameForward()
    Dim appValue As ReDimUI

    If mCloseHeld Then Exit Sub
    RdxHoldPump
    ' A window is active again: a selection rule that waited for one sets.
    For Each appValue In mApps
        appValue.ApplyPendingSelectionRule
    Next appValue
    SyncKeyCapture
    RefreshAccessKeys
    If HasPendingWork() Then RequestPump
    CheckSystemLook
    RdxReleasePump
End Sub

' A selection the user makes in the workbook after a close began means
' the close was cancelled.
Private Sub mExcelApp_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    If mCloseHeld Then
        If Not Sh.Parent Is ThisWorkbook Then Exit Sub
        ResumeAfterClose
    End If
    RdxHoldPump
    ' An unlocked cell selected on a protected surface types as any cell
    ' does; a locked one has the surface hold its keys again.
    SyncSurfaceKeys
    CheckSystemLook
    RdxReleasePump
End Sub

Public Property Get App(ByVal targetAppId As String) As ReDimUI
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        Set App = ReDimUI.App(targetAppId)
        Exit Property
    End If
    EnsureFactory
    If Not TryGetObject(mApps, targetAppId, appValue) Then
        RaiseError ERROR_NOT_FOUND, "App", _
            "No mounted app is named '" & targetAppId & "'. Call Mount first."
    End If
    Set App = appValue
End Property

Public Property Get HasApp(ByVal targetAppId As String) As Boolean
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        HasApp = ReDimUI.HasApp(targetAppId)
        Exit Property
    End If
    EnsureFactory
    HasApp = TryGetObject(mApps, targetAppId, appValue)
End Property

Public Property Get Sender() As ReDimUI
    Set Sender = ReDimUI.FactorySender
End Property

Public Property Get SenderApp() As ReDimUI
    Set SenderApp = ReDimUI.FactorySenderApp
End Property

' The id of what a handler runs for: a control's, or an op's or a job's
' when the handler is its step or outcome handler.
Public Property Get SenderId() As String
    If Not ReDimUI.FactorySender Is Nothing Then
        SenderId = ReDimUI.FactorySender.OwnId
    End If
End Property

' A control's, op's, or job's id, whatever its role.
Friend Property Get OwnId() As String
    OwnId = mComponentId
End Property

Friend Property Get FactorySender() As ReDimUI
    Set FactorySender = mSenderComponent
End Property

Friend Property Get FactorySenderApp() As ReDimUI
    Set FactorySenderApp = mSenderApp
End Property

' Makes a control, op, or job ReDimUI.Sender for code ReDim runs outside a
' handler call, as an op's body inside the pump, handing back what was
' Sender so the caller can put it back the same way.
Friend Sub SwapSender( _
    ByVal hostApp As ReDimUI, _
    ByVal senderValue As ReDimUI, _
    ByRef priorApp As ReDimUI, _
    ByRef priorSender As ReDimUI _
)
    If Not IsFactory(Me) Then
        ReDimUI.SwapSender hostApp, senderValue, priorApp, priorSender
        Exit Sub
    End If
    Set priorApp = mSenderApp
    Set priorSender = mSenderComponent
    Set mSenderApp = hostApp
    Set mSenderComponent = senderValue
End Sub

' Entry point for ReDimHost.RdxDispatch. Resolves the clicked shape to its
' component, applies click guards, and invokes the handler with sender context.
Friend Sub DispatchShape(ByVal clickedName As String)
    Dim appValue As ReDimUI
    Dim componentValue As ReDimUI
    Dim targetAppId As String
    Dim targetComponentId As String
    Dim targetPart As String
    Dim focusApp As ReDimUI
    Dim commitError As Long
    Dim commitDescription As String

    If Not IsFactory(Me) Then
        ReDimUI.DispatchShape clickedName
        Exit Sub
    End If
    EnsureFactory
    ' A click on a control after a close began: the close was cancelled.
    ResumeAfterClose
    ' The surface holds its keys again after a box such as the Name Box
    ' had them, or after a sheet change events did not report.
    SyncSurfaceKeys
    If Not ParseShapeName(clickedName, targetAppId, targetComponentId, targetPart) Then
        Exit Sub
    End If
    If Not TryGetObject(mApps, targetAppId, appValue) Then
        ' An app a reset of the project forgot builds again from the macro
        ' it recorded, and the click goes on to the control it drew.
        If Not RebuildForgottenApp(targetAppId) Then Exit Sub
        If Not TryGetObject(mApps, targetAppId, appValue) Then Exit Sub
    End If
    If Not appValue.TryGetComponent(targetComponentId, componentValue) Then Exit Sub
    ' A click on the control: the press that led to it was on it.
    componentValue.CancelOffPress
    If targetPart = "tt" Then
        appValue.DismissTooltip
        Exit Sub
    End If
    ' A click anywhere else closes an open list, even a click the target
    ' then ignores.
    appValue.CloseListsExcept targetComponentId
    ' It also ends keyboard focus held elsewhere, so a field commits
    ' before the clicked control's handler runs. A float field clicked
    ' to focus takes focus over itself, and a click on a modal's chrome
    ' leaves the dialog's focus alone.
    If LenB(mFocusComponentId) > 0 Then
        If mFocusAppId <> targetAppId _
            Or mFocusComponentId <> targetComponentId Then
            If Not componentValue.IsFloatField _
                And Left$(targetComponentId, 4) <> "mdl_" Then
                ' A listener on the field's key that fails as it commits
                ' goes to its app's sink, and the click goes on; it went
                ' nowhere, and took the click with it.
                Set focusApp = FindKeyed(mApps, mFocusAppId)
                On Error Resume Next
                EndKeyboardFocus
                commitError = Err.Number
                commitDescription = Err.Description
                On Error GoTo 0
                If commitError <> 0 And Not focusApp Is Nothing Then
                    focusApp.ReportAppError HandlerFailureText(Nothing, vbNullString, _
                        commitError, commitDescription)
                End If
            End If
        End If
    End If
    If Not componentValue.CanClick Then Exit Sub
    componentValue.MarkClicked
    Set mSenderApp = appValue
    Set mSenderComponent = componentValue
    mSenderPartName = targetPart
    On Error GoTo HandlerFailed
    componentValue.RunClickBehavior
    On Error GoTo 0
    Set mSenderApp = Nothing
    Set mSenderComponent = Nothing
    mSenderPartName = vbNullString
    Exit Sub

HandlerFailed:
    Dim failure As String
    failure = HandlerFailureText(componentValue, componentValue.ClickHandlerName, _
        Err.Number, Err.Description)
    On Error GoTo 0
    Set mSenderApp = Nothing
    Set mSenderComponent = Nothing
    mSenderPartName = vbNullString
    appValue.ReportAppError failure
End Sub

' An app a reset of the project forgot, whose shape was clicked: runs the
' macro it recorded with RebuildsWith, once, and says whether the app is
' mounted again. A macro that cannot run leaves the app forgotten.
Private Function RebuildForgottenApp(ByVal targetAppId As String) As Boolean
    Dim recorded As String
    Dim appValue As ReDimUI

    If mRebuilding Then Exit Function
    recorded = RecordedRebuild(targetAppId)
    If LenB(recorded) = 0 Then Exit Function
    mRebuilding = True
    RdxHoldPump
    On Error Resume Next
    Application.Run recorded
    On Error GoTo 0
    RdxReleasePump
    mRebuilding = False
    RebuildForgottenApp = TryGetObject(mApps, targetAppId, appValue)
End Function

' The macro an app recorded with RebuildsWith, "" for none.
Private Function RecordedRebuild(ByVal targetAppId As String) As String
    Dim recorded As String

    On Error Resume Next
    recorded = ThisWorkbook.Names(REBUILD_NAME_PREFIX & targetAppId).RefersTo
    On Error GoTo 0
    ' A text name reads back as ="Module.Build".
    If Len(recorded) < 4 Then Exit Function
    RecordedRebuild = Replace(Mid$(recorded, 3, Len(recorded) - 3), """""", """")
End Function

' A handler failure as the error sink or status bar reports it, naming
' the procedure and what ran it: "ReDim handler error 13 in Orders.Save
' for component 'save': Type mismatch". Without a sender, forWords names
' what ran it, such as a state key.
Private Function HandlerFailureText( _
    ByVal senderValue As ReDimUI, _
    ByVal handlerProc As String, _
    ByVal errNumber As Long, _
    ByVal errText As String, _
    Optional ByVal forWords As String _
) As String
    HandlerFailureText = "ReDim handler error " & errNumber
    If LenB(handlerProc) > 0 Then HandlerFailureText = HandlerFailureText & " in " & handlerProc
    If Not senderValue Is Nothing Then
        HandlerFailureText = HandlerFailureText & " for " & senderValue.SenderWords
    ElseIf LenB(forWords) > 0 Then
        HandlerFailureText = HandlerFailureText & " for " & forWords
    End If
    HandlerFailureText = HandlerFailureText & ": " & errText
End Function

' What a handler ran for, in an error message.
Friend Property Get SenderWords() As String
    Select Case mRole
        Case ROLE_ASYNC_OP
            SenderWords = "async op '" & mComponentId & "'"
        Case ROLE_JOB
            SenderWords = "job '" & mComponentId & "'"
        Case Else
            SenderWords = "component '" & mComponentId & "'"
    End Select
End Property

' The procedure a click runs, for an error message about it.
Friend Property Get ClickHandlerName() As String
    If LenB(mAsyncClickProc) > 0 Then
        ClickHandlerName = mAsyncClickProc
    Else
        ClickHandlerName = mClickProc
    End If
End Property

Public Property Get SenderPart() As String
    SenderPart = ReDimUI.FactorySenderPart
End Property

' ---------------------------------------------------------------
' Keyboard focus: one field at a time owns typed characters, routed
' through ReDimHost.RdxKeyChar because OnKey can only target a standard
' module. Keys are bound only while a field is focused, so ordinary sheet
' typing is untouched the rest of the time. The exception is a protected
' app surface with a locked cell active, which holds the keys that type
' into a cell while nothing is focused.
' ---------------------------------------------------------------

Friend Sub DispatchKey(ByVal keyText As String)
    Dim appValue As ReDimUI
    Dim componentValue As ReDimUI
    Dim keyError As Long
    Dim keyErrorText As String

    If Not IsFactory(Me) Then
        ReDimUI.DispatchKey keyText
        Exit Sub
    End If
    EnsureFactory
    If LenB(mFocusComponentId) = 0 Then
        HandleUnfocusedKey keyText
        Exit Sub
    End If
    ' The keypad's decimal key types the separator Excel would.
    If keyText = "{DECIMAL}" Then keyText = DecimalMark()
    Set appValue = FindKeyed(mApps, mFocusAppId)
    If appValue Is Nothing Then
        ClearKeyboardFocus
        Exit Sub
    End If
    Set componentValue = appValue.PeekComponent(mFocusComponentId)
    If componentValue Is Nothing Then
        ClearKeyboardFocus
        Exit Sub
    End If
    ' A key's failure counts as a pump fault and goes to the app's sink,
    ' as a click's does; clearing the trap here hid it from both.
    On Error Resume Next
    componentValue.HandleKey appValue, keyText
    keyError = Err.Number
    keyErrorText = Err.Description
    On Error GoTo 0
    If keyError <> 0 Then
        NoteTickFault
        appValue.ReportAppError HandlerFailureText(componentValue, vbNullString, _
            keyError, keyErrorText)
    End If
End Sub

Friend Sub SetKeyboardFocus(ByVal hostApp As ReDimUI, ByVal componentValue As ReDimUI)
    Dim previousApp As ReDimUI
    Dim previousComponent As ReDimUI
    Dim leaveError As Long
    Dim leaveDescription As String
    Dim focusBefore As String
    Dim focusTaken As Boolean

    If Not IsFactory(Me) Then
        ReDimUI.SetKeyboardFocus hostApp, componentValue
        Exit Sub
    End If
    EnsureFactory
    focusBefore = mFocusAppId & "|" & mFocusComponentId
    If LenB(mFocusComponentId) > 0 Then
        Set previousApp = FindKeyed(mApps, mFocusAppId)
        If Not previousApp Is Nothing Then
            Set previousComponent = _
                previousApp.PeekComponent(mFocusComponentId)
            If Not previousComponent Is Nothing Then
                ' The field left commits, which runs the app's handlers; one
                ' that raises must not leave the handoff flag up, or every
                ' later blur would keep the keys captured.
                mFocusHandoff = True
                On Error Resume Next
                previousComponent.LeaveFocus previousApp, True
                leaveError = Err.Number
                leaveDescription = Err.Description
                On Error GoTo 0
                mFocusHandoff = False
            End If
        End If
    End If
    ' A handler the commit ran may have given focus elsewhere, as a
    ' Confirm does to its OK, or unmounted the app asking for it; either
    ' stands, where focus went on to a control under the dialog, or to a
    ' dead app with the keys still bound.
    If LenB(mFocusComponentId) > 0 Then
        focusTaken = (mFocusAppId & "|" & mFocusComponentId <> focusBefore)
    End If
    If Not focusTaken And HasApp(hostApp.AppId) Then
        mFocusAppId = hostApp.AppId
        mFocusComponentId = componentValue.ComponentId
        mCaretBlinkMs = SystemCaretBlinkMs()
        ' Keys are captured only while the app's sheet is in front: a
        ' dialog raised on a sheet behind must not swallow typing on the
        ' one in view.
        SyncKeyCapture
        RequestPump
    End If
    ' The new control has the focus and draws as focused; what failed in
    ' the old one's commit goes to its app's error sink.
    If leaveError <> 0 Then
        previousApp.ReportAppError HandlerFailureText(previousComponent, vbNullString, _
            leaveError, leaveDescription)
    End If
End Sub

' A captured key with nothing focused. On a protected app surface whose
' locked cell has the keyboard, a key that types into a cell ends here:
' in the cell, Excel would answer it with its protected-cell notice. Any
' other key was not the surface's to keep: typed into a box that has the
' keyboard instead of the grid, into an unlocked cell, on another sheet,
' or left bound by a reset of the project under a focused field. The keys
' go back to Excel, and a typing key goes on to where it was typed.
Private Sub HandleUnfocusedKey(ByVal keyText As String)
    If SurfaceWantsKeys(True) Then
        ' A capture a reset left behind drops to the keys the surface holds.
        HoldSurfaceKeys
        If RdxKeyTypesIntoCell(keyText) Then Exit Sub
    Else
        ReleaseTypingKeys
    End If
    If Not RdxKeyTypesIntoCell(keyText) Then Exit Sub
    Select Case keyText
        Case "{APOS}"
            RdxSendKeyOn "'"
        Case "{QUOTE}"
            RdxSendKeyOn """"
        Case "{DECIMAL}"
            RdxSendKeyOn DecimalMark()
        Case Else
            RdxSendKeyOn keyText
    End Select
End Sub

' Whether the sheet in front is a protected app surface whose active cell
' is locked, with no control focused and no close under way: a key that
' types into a cell there would raise Excel's protected-cell notice. For a
' key in hand, the grid must also have the keyboard, since a box that has
' it instead, the ribbon's search say, takes its own typing.
Private Function SurfaceWantsKeys(Optional ByVal forKey As Boolean = False) As Boolean
    Dim appValue As ReDimUI
    Dim frontSheet As Object
    Dim surfaceFound As Boolean

    If mCloseHeld Or LenB(mFocusComponentId) > 0 Then Exit Function
    On Error GoTo NotWanted
    Set frontSheet = ActiveSheet
    For Each appValue In mApps
        If appValue.Sheet Is frontSheet Then
            If appValue.IsSurfaceProtected Then surfaceFound = True
        End If
    Next appValue
    If Not surfaceFound Then Exit Function
    ' The live protection too: one taken off by hand, or by another app's
    ' Unmount, leaves the cells to the user.
    If Not frontSheet.ProtectContents Then Exit Function
    ' A merged cell of mixed locking reads Null, which counts as locked.
    If ActiveCell.Locked = False Then Exit Function
    If forKey Then
        If Not RdxKeyboardOnGrid() Then Exit Function
    End If
    SurfaceWantsKeys = True
NotWanted:
End Function

' The keys a protected surface holds follow the sheet in front and its
' active cell while no control is focused: held on a protected app sheet
' whose active cell is locked, and let go everywhere else.
Friend Sub SyncSurfaceKeys()
    If Not IsFactory(Me) Then
        ReDimUI.SyncSurfaceKeys
        Exit Sub
    End If
    EnsureFactory
    If LenB(mFocusComponentId) > 0 Then Exit Sub
    If SurfaceWantsKeys() Then
        HoldSurfaceKeys
    ElseIf RdxSurfaceKeysHeld() Or RdxKeysCaptured() Then
        ReleaseTypingKeys
    End If
End Sub

' The surface's keys held, and a focused control's other keys let go, with
' the shortcuts and hot keys those shared bound again.
Private Sub HoldSurfaceKeys()
    If RdxSurfaceKeysHeld() And Not RdxKeysCaptured() Then Exit Sub
    RdxHoldSurfaceKeys
    RebindShortcuts
    RearmHotKeys
End Sub

' An app's hot keys go back to it once the typing keys change hands: a
' focused field's capture took any it shared, the surface's keys take a
' typing key one binds, and a key let go resets to Excel's.
Private Sub RearmHotKeys()
    Dim appValue As ReDimUI

    If mCloseHeld Or mApps Is Nothing Then Exit Sub
    For Each appValue In mApps
        appValue.RebindHotKeys
    Next appValue
End Sub

' The keys follow the focused app's sheet: captured while it is in
' front, released while another sheet is. With nothing focused they are
' the surface's to hold or let go.
Private Sub SyncKeyCapture()
    Dim appValue As ReDimUI
    Dim componentValue As ReDimUI

    If LenB(mFocusComponentId) = 0 Then
        SyncSurfaceKeys
        Exit Sub
    End If
    Set appValue = FindKeyed(mApps, mFocusAppId)
    If appValue Is Nothing Then Exit Sub
    If SheetInFront(appValue) Then
        RdxBindKeys
        Set componentValue = appValue.PeekComponent(mFocusComponentId)
        If Not componentValue Is Nothing Then componentValue.RebaseFocusSelection appValue.Sheet
    Else
        ReleaseTypingKeys
    End If
End Sub

' The typing keys go back to Excel, and the shortcuts and hot keys that
' share some of them (Ctrl+Z, say, or an arrow) take theirs again.
Private Sub ReleaseTypingKeys()
    RdxReleaseKeys
    RebindShortcuts
    RearmHotKeys
End Sub

' The Windows caret blink interval, or 0 when the user turned blinking
' off (GetCaretBlinkTime reports INFINITE) or the call fails.
Private Function SystemCaretBlinkMs() As Long
    Dim reportedMs As Long

    reportedMs = GetCaretBlinkTime()
    If reportedMs > 0 Then SystemCaretBlinkMs = reportedMs
End Function

Friend Property Get CaretBlinkMs() As Long
    If Not IsFactory(Me) Then
        CaretBlinkMs = ReDimUI.CaretBlinkMs
        Exit Property
    End If
    CaretBlinkMs = mCaretBlinkMs
End Property

' Runs a handler with ReDimUI.Sender set to the component, as a click,
' a key, or the pump fires it; a failure goes to the app's error handler
' and returns False.
Friend Function RunHandlerAs( _
    ByVal hostApp As ReDimUI, _
    ByVal componentValue As ReDimUI, _
    ByVal handlerProc As String _
) As Boolean
    Dim priorApp As ReDimUI
    Dim priorComponent As ReDimUI
    Dim failure As String

    If Not IsFactory(Me) Then
        RunHandlerAs = ReDimUI.RunHandlerAs(hostApp, componentValue, handlerProc)
        Exit Function
    End If
    Set priorApp = mSenderApp
    Set priorComponent = mSenderComponent
    Set mSenderApp = hostApp
    Set mSenderComponent = componentValue
    ' Every handler ReDim runs holds the pump: a breakpoint in one stops
    ' in the debugger with no WM_TIMER due, whatever started it.
    RdxHoldPump
    On Error GoTo HandlerFailed
    Application.Run handlerProc
    On Error GoTo 0
    RdxReleasePump
    Set mSenderApp = priorApp
    Set mSenderComponent = priorComponent
    RunHandlerAs = True
    Exit Function
HandlerFailed:
    failure = HandlerFailureText(componentValue, handlerProc, Err.Number, Err.Description)
    On Error GoTo 0
    RdxReleasePump
    Set mSenderApp = priorApp
    Set mSenderComponent = priorComponent
    hostApp.ReportAppError failure
End Function

' Runs a job's step with the job as ReDimUI.Sender, so a step shared by
' several jobs reads its TagValue, and returns what the step returned.
' A failure goes back to the job, which finishes through OnFail.
Friend Function RunStepAs( _
    ByVal hostApp As ReDimUI, _
    ByVal senderValue As ReDimUI, _
    ByVal stepProc As String _
) As Variant
    Dim priorApp As ReDimUI
    Dim priorComponent As ReDimUI
    Dim failNumber As Long
    Dim failSource As String
    Dim failDescription As String

    If Not IsFactory(Me) Then
        RunStepAs = ReDimUI.RunStepAs(hostApp, senderValue, stepProc)
        Exit Function
    End If
    Set priorApp = mSenderApp
    Set priorComponent = mSenderComponent
    Set mSenderApp = hostApp
    Set mSenderComponent = senderValue
    RdxHoldPump
    On Error GoTo StepFailed
    RunStepAs = Application.Run(stepProc)
    On Error GoTo 0
    RdxReleasePump
    Set mSenderApp = priorApp
    Set mSenderComponent = priorComponent
    Exit Function
StepFailed:
    failNumber = Err.Number
    failSource = Err.Source
    failDescription = Err.Description
    On Error GoTo 0
    RdxReleasePump
    Set mSenderApp = priorApp
    Set mSenderComponent = priorComponent
    Err.Raise failNumber, failSource, failDescription
End Function

' Binds Alt plus each access key the active sheet's apps declare and
' releases the rest, so the chords belong to ReDim only while an app
' sheet is in front. Shortcuts follow once any control has declared one,
' and what is bound is kept in a workbook name as well.
Friend Sub RefreshAccessKeys(Optional ByVal shortcutDeclared As Boolean = False)
    Dim appValue As ReDimUI
    Dim wantedKeys As String
    Dim declaredKeys As String
    Dim idx As Long
    Dim keyLetter As String

    If Not IsFactory(Me) Then
        ReDimUI.RefreshAccessKeys shortcutDeclared
        Exit Sub
    End If
    EnsureFactory
    If shortcutDeclared Then mShortcutsDeclared = True
    On Error Resume Next
    For Each appValue In mApps
        If appValue.Sheet Is ActiveSheet And Not mCloseHeld Then
            declaredKeys = appValue.AccessKeyLetters
            For idx = 1 To Len(declaredKeys)
                keyLetter = Mid$(declaredKeys, idx, 1)
                If InStr(wantedKeys, keyLetter) = 0 Then
                    wantedKeys = wantedKeys & keyLetter
                End If
            Next idx
        End If
    Next appValue
    For idx = 1 To Len(mBoundAccessKeys)
        keyLetter = Mid$(mBoundAccessKeys, idx, 1)
        If InStr(wantedKeys, keyLetter) = 0 Then Application.OnKey "%" & keyLetter
    Next idx
    For idx = 1 To Len(wantedKeys)
        keyLetter = Mid$(wantedKeys, idx, 1)
        If InStr(mBoundAccessKeys, keyLetter) = 0 Then
            Application.OnKey "%" & keyLetter, "'RdxAccessKey """ & keyLetter & """'"
        End If
    Next idx
    On Error GoTo 0
    mBoundAccessKeys = wantedKeys
    If mShortcutsDeclared Then RefreshShortcuts
    If LenB(mRecordedKeys) > 0 Or LenB(mBoundAccessKeys) > 0 Or LenB(mBoundShortcuts) > 0 Then
        If mRecordedKeys <> mBoundAccessKeys & Chr$(2) & mBoundShortcuts Then RecordBoundKeys
    End If
End Sub

' Writes the keys bound now to the workbook name, each access key as its
' Alt chord and each shortcut as its code, between spaces.
Private Sub RecordBoundKeys()
    Dim listed As String
    Dim idx As Long

    For idx = 1 To Len(mBoundAccessKeys)
        listed = listed & " %" & Mid$(mBoundAccessKeys, idx, 1)
    Next idx
    listed = Trim$(listed & Replace(mBoundShortcuts, Chr$(1), " "))
    On Error Resume Next
    ThisWorkbook.Names(BOUND_KEYS_NAME).Delete
    If LenB(listed) > 0 Then
        ThisWorkbook.Names.Add BOUND_KEYS_NAME, "=""" & listed & """", False
    End If
    On Error GoTo 0
    If LenB(listed) > 0 Then
        mRecordedKeys = mBoundAccessKeys & Chr$(2) & mBoundShortcuts
    Else
        mRecordedKeys = vbNullString
    End If
End Sub

' Releases each key the workbook name lists that ReDim has not bound now:
' keys a session bound before a reset of the project lost its record of
' them, which Excel would otherwise keep sending to ReDim, even after the
' workbook closed.
Private Sub ReleaseRecordedKeys()
    Dim recorded As String
    Dim listedCodes() As String
    Dim idx As Long

    On Error Resume Next
    recorded = ThisWorkbook.Names(BOUND_KEYS_NAME).RefersTo
    On Error GoTo 0
    If Len(recorded) < 4 Then Exit Sub
    listedCodes = Split(Mid$(recorded, 3, Len(recorded) - 3), " ")
    On Error Resume Next
    For idx = 0 To UBound(listedCodes)
        If LenB(listedCodes(idx)) > 0 Then
            If Not KeyBoundNow(listedCodes(idx)) Then Application.OnKey listedCodes(idx)
        End If
    Next idx
    ThisWorkbook.Names(BOUND_KEYS_NAME).Delete
    On Error GoTo 0
    mRecordedKeys = vbNullString
End Sub

' Whether ReDim has an OnKey code bound now, as a shortcut or as the Alt
' chord of an access key.
Private Function KeyBoundNow(ByVal keyCode As String) As Boolean
    KeyBoundNow = CodeListHas(mBoundShortcuts, keyCode) Or AccessChordBound(keyCode)
End Function

' Whether an OnKey code is the Alt chord of an access key bound now.
Private Function AccessChordBound(ByVal keyCode As String) As Boolean
    If Len(keyCode) <> 2 Or Left$(keyCode, 1) <> "%" Then Exit Function
    AccessChordBound = (InStr(1, mBoundAccessKeys, Right$(keyCode, 1), vbTextCompare) > 0)
End Function

' Binds each shortcut the active sheet's apps declare and releases the
' rest, as access keys are; a released key goes back to Excel.
Private Sub RefreshShortcuts()
    Dim appValue As ReDimUI
    Dim wantedCodes As String
    Dim listedCodes() As String
    Dim idx As Long

    On Error Resume Next
    For Each appValue In mApps
        If appValue.Sheet Is ActiveSheet And Not mCloseHeld Then
            listedCodes = Split(appValue.ShortcutCodes, Chr$(1))
            For idx = 0 To UBound(listedCodes)
                If LenB(listedCodes(idx)) > 0 Then
                    If Not CodeListHas(wantedCodes, listedCodes(idx)) Then
                        wantedCodes = CodeListAdd(wantedCodes, listedCodes(idx))
                    End If
                End If
            Next idx
        End If
    Next appValue
    ' A chord the focus capture holds stays with it either way: a shortcut
    ' bound over it took a focused field's Ctrl+Z, and one let go reset it
    ' to Excel's. The shortcut is still listed, so a captured key reaches
    ' it, and RebindShortcuts binds it when the capture lets go.
    listedCodes = Split(mBoundShortcuts, Chr$(1))
    For idx = 0 To UBound(listedCodes)
        If LenB(listedCodes(idx)) > 0 Then
            If Not CodeListHas(wantedCodes, listedCodes(idx)) Then
                ' An access key bound a moment ago may use the same chord.
                If Not AccessChordBound(listedCodes(idx)) _
                    And Not RdxCaptureHolds(listedCodes(idx)) Then
                    Application.OnKey listedCodes(idx)
                End If
            End If
        End If
    Next idx
    listedCodes = Split(wantedCodes, Chr$(1))
    For idx = 0 To UBound(listedCodes)
        If LenB(listedCodes(idx)) > 0 Then
            If Not CodeListHas(mBoundShortcuts, listedCodes(idx)) _
                And Not RdxCaptureHolds(listedCodes(idx)) Then
                BindShortcut listedCodes(idx)
            End If
        End If
    Next idx
    On Error GoTo 0
    mBoundShortcuts = wantedCodes
End Sub

' A focused field's release gives its keys back to Excel, and a shortcut
' can share one (Ctrl+A, say, which the field took for select-all); the
' bound shortcuts take their keys again.
Private Sub RebindShortcuts()
    Dim listedCodes() As String
    Dim idx As Long

    If LenB(mBoundShortcuts) = 0 Then Exit Sub
    listedCodes = Split(mBoundShortcuts, Chr$(1))
    On Error Resume Next
    For idx = 0 To UBound(listedCodes)
        If LenB(listedCodes(idx)) > 0 Then BindShortcut listedCodes(idx)
    Next idx
    On Error GoTo 0
End Sub

Private Sub BindShortcut(ByVal keyCode As String)
    Application.OnKey keyCode, "'RdxShortcut """ & keyCode & """'"
End Sub

' Lists of shortcut codes: each code closed in Chr$(1) marks, so "{F5}"
' is not found inside "+{F5}", compared without regard to case.
Private Function CodeListHas(ByVal codeList As String, ByVal keyCode As String) As Boolean
    CodeListHas = (InStr(1, codeList, Chr$(1) & keyCode & Chr$(1), vbTextCompare) > 0)
End Function

Private Function CodeListAdd(ByVal codeList As String, ByVal keyCode As String) As String
    If LenB(codeList) = 0 Then codeList = Chr$(1)
    CodeListAdd = codeList & keyCode & Chr$(1)
End Function

' The first app on the active sheet whose palette key this is opens its
' palette; True when one did.
Private Function ActiveSheetOpensPalette(ByVal keyCode As String) As Boolean
    Dim appValue As ReDimUI

    For Each appValue In mApps
        If appValue.Sheet Is ActiveSheet Then
            If appValue.PaletteKeyIs(keyCode) Then
                appValue.OpenCommandPalette
                ActiveSheetOpensPalette = True
                Exit Function
            End If
        End If
    Next appValue
End Function

' The first app on the active sheet with a control declaring the key, as
' a shortcut or an access key, clicks that control; True when one did.
Private Function ActiveSheetActivates(ByVal keyText As String, ByVal byShortcut As Boolean) As Boolean
    Dim appValue As ReDimUI

    For Each appValue In mApps
        If appValue.Sheet Is ActiveSheet Then
            If appValue.ActivateDeclared(keyText, byShortcut) Then
                ActiveSheetActivates = True
                Exit Function
            End If
        End If
    Next appValue
End Function

' A shortcut: the first app on the active sheet with a control declaring
' it clicks that control.
Friend Sub DispatchShortcut(ByVal keyCode As String)
    If Not IsFactory(Me) Then
        ReDimUI.DispatchShortcut keyCode
        Exit Sub
    End If
    EnsureFactory
    If ActiveSheetActivates(keyCode, True) Then Exit Sub
    If ActiveSheetOpensPalette(keyCode) Then Exit Sub
    ' Nothing on the sheet in front took the key. A binding left by a sheet
    ' change Excel did not report, or by a reset of the project, is set
    ' right, and a key that no control here declares goes back to Excel,
    ' or to the access key whose chord it is.
    RefreshAccessKeys
    If CodeListHas(mBoundShortcuts, keyCode) Then Exit Sub
    On Error Resume Next
    If AccessChordBound(keyCode) Then
        Application.OnKey keyCode, "'RdxAccessKey """ & Right$(keyCode, 1) & """'"
    Else
        Application.OnKey keyCode
    End If
    On Error GoTo 0
End Sub

' A key a focused control captured arrives by its name, such as {UNDO}. A
' shortcut declared on a key that sends that name still clicks its
' control, as it would with no control focused: only a field keeps its
' editing keys. True when a shortcut took the key.
Friend Function DispatchCapturedChord(ByVal keyText As String) As Boolean
    Dim listedCodes() As String
    Dim idx As Long

    If Not IsFactory(Me) Then
        DispatchCapturedChord = ReDimUI.DispatchCapturedChord(keyText)
        Exit Function
    End If
    If LenB(mBoundShortcuts) = 0 Or Len(keyText) < 3 Then Exit Function
    listedCodes = Split(RdxCapturedCodes(keyText), Chr$(1))
    For idx = 0 To UBound(listedCodes)
        If LenB(listedCodes(idx)) > 0 Then
            If CodeListHas(mBoundShortcuts, listedCodes(idx)) Then
                If ActiveSheetActivates(listedCodes(idx), True) Then
                    DispatchCapturedChord = True
                    Exit Function
                End If
            End If
        End If
    Next idx
End Function

' Test seam: the shortcut codes bound now, in their Chr$(1)-marked list.
Friend Property Get BoundShortcuts() As String
    If Not IsFactory(Me) Then
        BoundShortcuts = ReDimUI.BoundShortcuts
        Exit Property
    End If
    BoundShortcuts = mBoundShortcuts
End Property

' Alt plus a letter: the first app on the active sheet with a control
' declaring it clicks that control.
Friend Sub DispatchAccessKey(ByVal keyLetter As String)
    If Not IsFactory(Me) Then
        ReDimUI.DispatchAccessKey keyLetter
        Exit Sub
    End If
    EnsureFactory
    If ActiveSheetActivates(LCase$(keyLetter), False) Then Exit Sub
    ' As for a shortcut: the bindings are set right for the sheet in front,
    ' and a chord that no control here declares goes back to Excel, or to
    ' the shortcut that uses it.
    RefreshAccessKeys
    If InStr(1, mBoundAccessKeys, keyLetter, vbTextCompare) > 0 Then Exit Sub
    On Error Resume Next
    If CodeListHas(mBoundShortcuts, "%" & keyLetter) Then
        BindShortcut "%" & keyLetter
    Else
        Application.OnKey "%" & keyLetter
    End If
    On Error GoTo 0
End Sub

' Ends keyboard focus the way a click elsewhere does: a field commits,
' any other control drops its ring.
Friend Sub EndKeyboardFocus()
    Dim focusApp As ReDimUI
    Dim focusedValue As ReDimUI

    If Not IsFactory(Me) Then
        ReDimUI.EndKeyboardFocus
        Exit Sub
    End If
    If LenB(mFocusComponentId) = 0 Then Exit Sub
    Set focusApp = FindKeyed(mApps, mFocusAppId)
    If Not focusApp Is Nothing Then
        Set focusedValue = focusApp.PeekComponent(mFocusComponentId)
    End If
    If focusedValue Is Nothing Then
        ClearKeyboardFocus
    Else
        focusedValue.LeaveFocus focusApp, True
    End If
End Sub

Friend Sub ClearKeyboardFocus()
    If Not IsFactory(Me) Then
        ReDimUI.ClearKeyboardFocus
        Exit Sub
    End If
    mFocusAppId = vbNullString
    mFocusComponentId = vbNullString
    If Not mFocusHandoff Then
        ' A protected surface in front keeps the keys that type into a
        ' cell; the rest go back to Excel.
        If SurfaceWantsKeys() Then
            HoldSurfaceKeys
        Else
            ReleaseTypingKeys
        End If
    End If
End Sub

' Test seam: consumed by the first TickApp that polls after it is set.
' Single-app scenarios only; with several apps mounted the first app in
' registry order consumes the edge.
Friend Sub ForcePressEdge()
    If Not IsFactory(Me) Then
        ReDimUI.ForcePressEdge
        Exit Sub
    End If
    mForcePressEdge = True
End Sub

Friend Function ConsumeForcedPressEdge() As Boolean
    If Not IsFactory(Me) Then
        ConsumeForcedPressEdge = ReDimUI.ConsumeForcedPressEdge
        Exit Function
    End If
    ConsumeForcedPressEdge = mForcePressEdge
    mForcePressEdge = False
End Function

' Test seam: pointer-driven behavior (outside presses, drags, holds, and
' hover) reads this sheet position, with buttonDown as the left button,
' instead of the cursor and the mouse until ClearPointerOverride.
Friend Sub OverridePointer( _
    ByVal pointsX As Double, _
    ByVal pointsY As Double, _
    Optional ByVal buttonDown As Boolean = False _
)
    If Not IsFactory(Me) Then
        ReDimUI.OverridePointer pointsX, pointsY, buttonDown
        Exit Sub
    End If
    mPointerOverridden = True
    mPointerX = pointsX
    mPointerY = pointsY
    mPointerButtonHeld = buttonDown
    mFramePointerState = 0
End Sub

Friend Sub ClearPointerOverride()
    If Not IsFactory(Me) Then
        ReDimUI.ClearPointerOverride
        Exit Sub
    End If
    mPointerOverridden = False
    mPointerButtonHeld = False
    mFramePointerState = 0
End Sub

' The left button, and whether either button is down, from the override
' while one is set.
Friend Sub ReadButtons(ByRef leftDown As Boolean, ByRef eitherDown As Boolean)
    If Not IsFactory(Me) Then
        ReDimUI.ReadButtons leftDown, eitherDown
        Exit Sub
    End If
    If mPointerOverridden Then
        leftDown = mPointerButtonHeld
        eitherDown = leftDown
    Else
        leftDown = (GetAsyncKeyState(VK_LEFT_BUTTON) < 0)
        eitherDown = leftDown Or (GetAsyncKeyState(VK_RIGHT_BUTTON) < 0)
    End If
End Sub

' The pointer in sheet points, read at most once per pump frame and
' shared by every watch that asks for it. False when it cannot be mapped.
Friend Function FramePointer(ByRef pointsX As Double, ByRef pointsY As Double) As Boolean
    Dim screenPoint As RdxScreenPoint

    If Not IsFactory(Me) Then
        FramePointer = ReDimUI.FramePointer(pointsX, pointsY)
        Exit Function
    End If
    If mFramePointerState = 0 Then
        mFramePointerState = 2
        If mPointerOverridden Then
            mFramePointerX = mPointerX
            mFramePointerY = mPointerY
            mFramePointerState = 1
        ElseIf GetCursorPos(screenPoint) <> 0 Then
            mFramePointerX = ScreenToSheetPoints(screenPoint.pixelX, False)
            mFramePointerY = ScreenToSheetPoints(screenPoint.pixelY, True)
            If mFramePointerX <> UNMAPPABLE_POINTS _
                And mFramePointerY <> UNMAPPABLE_POINTS Then
                mFramePointerState = 1
            End If
        End If
    End If
    If mFramePointerState = 1 Then
        pointsX = mFramePointerX
        pointsY = mFramePointerY
        FramePointer = True
    End If
End Function

Friend Function PointerOverride( _
    ByRef pointsX As Double, _
    ByRef pointsY As Double _
) As Boolean
    If Not IsFactory(Me) Then
        PointerOverride = ReDimUI.PointerOverride(pointsX, pointsY)
        Exit Function
    End If
    If Not mPointerOverridden Then Exit Function
    pointsX = mPointerX
    pointsY = mPointerY
    PointerOverride = True
End Function

' The count of silently trapped faults since the last reset. The pump
' and key dispatch never surface errors to the user; this counter is
' how tests (and diagnostics) prove that silence was earned.
Friend Sub NoteTickFault()
    If Not IsFactory(Me) Then
        ReDimUI.NoteTickFault
        Exit Sub
    End If
    mTickFaults = mTickFaults + 1
End Sub

Public Property Get TickFaultCount() As Long
    If Not IsFactory(Me) Then
        TickFaultCount = ReDimUI.TickFaultCount
        Exit Property
    End If
    TickFaultCount = mTickFaults
End Property

Public Sub ResetTickFaults()
    If Not IsFactory(Me) Then
        ReDimUI.ResetTickFaults
        Exit Sub
    End If
    mTickFaults = 0
End Sub

Public Property Get HasKeyboardFocus() As Boolean
    If Not IsFactory(Me) Then
        HasKeyboardFocus = ReDimUI.HasKeyboardFocus
        Exit Property
    End If
    HasKeyboardFocus = (LenB(mFocusComponentId) > 0)
End Property

Public Property Get FocusedComponentId() As String
    If Not IsFactory(Me) Then
        FocusedComponentId = ReDimUI.FocusedComponentId
        Exit Property
    End If
    FocusedComponentId = mFocusComponentId
End Property

Friend Function IsComponentFocused( _
    ByVal targetAppId As String, _
    ByVal targetComponentId As String _
) As Boolean
    If Not IsFactory(Me) Then
        IsComponentFocused = ReDimUI.IsComponentFocused(targetAppId, targetComponentId)
        Exit Function
    End If
    IsComponentFocused = (mFocusAppId = targetAppId _
        And mFocusComponentId = targetComponentId)
End Function

Friend Property Get FactorySenderPart() As String
    FactorySenderPart = mSenderPartName
End Property

' One pump tick across every mounted app. Called by ReDimHost on WM_TIMER
' (animation frame rate) and by PumpOnce in deterministic tests. Must never
' raise. Animations advance every frame with measured elapsed time; ops,
' budget jobs, and toast expiry run on a 50 ms work cadence via an
' accumulator. A forced tick is one nominal 50 ms frame with work included,
' which keeps PumpOnce-driven tests deterministic.
Friend Sub TickAll(Optional ByVal forceWork As Boolean = False)
    Dim appValue As ReDimUI
    Dim nowMs As LongLong
    Dim elapsedMs As Long
    Dim runWork As Boolean

    If Not IsFactory(Me) Then
        ReDimUI.TickAll forceWork
        Exit Sub
    End If
    EnsureFactory
    ' Frame deltas come from QueryPerformanceCounter: GetTickCount64 stays
    ' at the ~15.6 ms system tick on modern Windows even when the timer
    ' period is raised, which is too coarse for frame arithmetic. The
    ' coarse clock remains nowMs for wall-clock gates (paces, TTLs).
    Dim nowPreciseMs As Double
    nowMs = GetTickCount64()
    nowPreciseMs = PreciseNowMs()
    If forceWork Then
        elapsedMs = 50
        runWork = True
        mWorkDebtMs = 0
    Else
        ' A frame counts 250 ms at most, clamped before CLng: after the
        ' pump stood still for 25 days the gap overflowed a Long at every
        ' frame, and the pump stopped for faults each time it started.
        If mLastTickPreciseMs = 0 Then
            elapsedMs = 16
        ElseIf nowPreciseMs - mLastTickPreciseMs > 250 Then
            elapsedMs = 250
        Else
            elapsedMs = CLng(nowPreciseMs - mLastTickPreciseMs)
        End If
        If elapsedMs < 1 Then elapsedMs = 1
        mWorkDebtMs = mWorkDebtMs + elapsedMs
        If mWorkDebtMs >= 50 Then
            runWork = True
            mWorkDebtMs = 0
        End If
    End If
    mLastTickPreciseMs = nowPreciseMs
    mFramePointerState = 0
    ' Renders inside a tick skip the ScreenUpdating toggle: flipping it at
    ' pump frequency redraws scroll bars and blips the cursor.
    mInPumpTick = True
    For Each appValue In mApps
        On Error Resume Next
        Err.Clear
        appValue.TickApp nowMs, elapsedMs, runWork
        If Err.Number <> 0 Then
            Err.Clear
            NoteTickFault
        End If
        On Error GoTo 0
    Next appValue
    If runWork Then
        On Error Resume Next
        CheckSystemLook
        If Err.Number <> 0 Then
            Err.Clear
            NoteTickFault
        End If
        On Error GoTo 0
    End If
    mInPumpTick = False
End Sub

Friend Property Get InPumpTick() As Boolean
    If Not IsFactory(Me) Then
        InPumpTick = ReDimUI.InPumpTick
    Else
        InPumpTick = mInPumpTick
    End If
End Property

Public Sub PumpOnce()
    ReDimUI.TickAll True
End Sub

' Opt-in: pin the cursor to a steady arrow while the pump is armed. Off by
' default so interactive shapes keep their hover hand; turn on if busy
' cursor flicker is visible on your hardware.
Public Sub PinPumpCursor(ByVal pinOn As Boolean)
    RdxSetCursorPin pinOn
End Sub

' Toasts slide in, glide up as others leave, and fade out, unless motion
' is reduced: then they appear, move, and leave at once. Reduction
' follows the Windows "Show animations in Windows" setting; pass True
' or False to override it, or nothing to follow Windows again.
Public Sub ReduceMotion(Optional ByVal motionOff As Variant)
    If Not IsFactory(Me) Then
        ReDimUI.ReduceMotion motionOff
        Exit Sub
    End If
    If IsMissing(motionOff) Then
        mMotionChoice = 0
    ElseIf CBool(motionOff) Then
        mMotionChoice = 1
    Else
        mMotionChoice = 2
    End If
End Sub

' True when animations should not play: the ReduceMotion override when
' set, else the Windows setting, read again at most once a second since
' users change it while frames ask many times a second.
Public Property Get MotionReduced() As Boolean
    Dim animationsOn As Long
    Dim nowMs As LongLong

    If Not IsFactory(Me) Then
        MotionReduced = ReDimUI.MotionReduced
        Exit Property
    End If
    Select Case mMotionChoice
        Case 1
            MotionReduced = True
        Case 2
            MotionReduced = False
        Case Else
            nowMs = GetTickCount64()
            If mMotionReadMs = 0 Or nowMs - mMotionReadMs >= 1000 Then
                animationsOn = 1
                mMotionOffWindows = False
                If SystemParametersInfo(SPI_GETCLIENTAREAANIMATION, 0, _
                    animationsOn, 0) <> 0 Then
                    mMotionOffWindows = (animationsOn = 0)
                End If
                mMotionReadMs = nowMs
            End If
            MotionReduced = mMotionOffWindows
    End Select
End Property

' Replaces words ReDim draws or announces on its own, such as "No rows"
' or ", button" for screen readers, for an app in another language;
' UITextKeys names them. "{0}", "{1}", and on in the words take the
' numbers and names of the moment. Controls take new words as they
' repaint, and Render repaints an app at once.
Public Sub SetUIText(ByVal textKey As String, ByVal wordsText As String)
    Dim textIndex As Long

    If Not IsFactory(Me) Then
        ReDimUI.SetUIText textKey, wordsText
        Exit Sub
    End If
    textIndex = UITextIndex(textKey, "SetUIText")
    mUIWords(textIndex) = wordsText
End Sub

' The words a UI text key holds now.
Public Property Get UIText(ByVal textKey As String) As String
    If Not IsFactory(Me) Then
        UIText = ReDimUI.UIText(textKey)
        Exit Property
    End If
    UIText = mUIWords(UITextIndex(textKey, "UIText"))
End Property

' Every UI text key, in order, for a translation table.
Public Property Get UITextKeys() As Variant
    If Not IsFactory(Me) Then
        UITextKeys = ReDimUI.UITextKeys
        Exit Property
    End If
    EnsureUIWords
    UITextKeys = mUITextNames
End Property

' Puts every UI text back to its English default.
Public Sub ResetUIText()
    If Not IsFactory(Me) Then
        ReDimUI.ResetUIText
        Exit Sub
    End If
    mUIWordsReady = False
    EnsureUIWords
End Sub

Friend Function UIWords(ByVal textIndex As Long) As String
    If Not mUIWordsReady Then EnsureUIWords
    UIWords = mUIWords(textIndex)
End Function

Private Sub EnsureUIWords()
    Dim textIndex As Long
    Dim tableEntries() As String
    Dim definedAs As String
    Dim splitAt As Long

    If mUIWordsReady Then Exit Sub
    tableEntries = Split(UI_TEXT_TABLE, "|")
    ReDim mUITextNames(1 To UI_TEXT_COUNT)
    ReDim mUIWords(1 To UI_TEXT_COUNT)
    For textIndex = 1 To UI_TEXT_COUNT
        definedAs = tableEntries(textIndex - 1)
        splitAt = InStr(definedAs, "=")
        mUITextNames(textIndex) = Left$(definedAs, splitAt - 1)
        mUIWords(textIndex) = Mid$(definedAs, splitAt + 1)
    Next textIndex
    mUIWordsReady = True
End Sub

' A UI text key's index, in any case; raises for a name that is none.
Private Function UITextIndex(ByVal textKey As String, ByVal memberName As String) As Long
    Dim textIndex As Long

    EnsureUIWords
    For textIndex = 1 To UI_TEXT_COUNT
        If StrComp(mUITextNames(textIndex), textKey, vbTextCompare) = 0 Then
            UITextIndex = textIndex
            Exit Function
        End If
    Next textIndex
    RaiseError ERROR_INVALID_ARGUMENT, memberName, _
        "No UI text is named '" & textKey & "'; UITextKeys lists the names."
End Function

' The UI text at textIndex with each "{n}" in it replaced by the nth
' fill, counting from 0. One pass, so braces a fill brings stay as they
' are.
Private Function Phrase(ByVal textIndex As Long, ParamArray fillIns() As Variant) As String
    Dim phraseText As String
    Dim scanFrom As Long
    Dim openAt As Long
    Dim closeAt As Long
    Dim fillToken As String

    phraseText = ReDimUI.UIWords(textIndex)
    scanFrom = 1
    Do
        openAt = InStr(scanFrom, phraseText, "{")
        If openAt = 0 Then Exit Do
        closeAt = InStr(openAt, phraseText, "}")
        If closeAt = 0 Then Exit Do
        fillToken = Mid$(phraseText, openAt + 1, closeAt - openAt - 1)
        Phrase = Phrase & Mid$(phraseText, scanFrom, openAt - scanFrom)
        If fillToken Like "#" And CLng(Val(fillToken)) <= UBound(fillIns) Then
            Phrase = Phrase & CStr(fillIns(CLng(Val(fillToken))))
        Else
            Phrase = Phrase & Mid$(phraseText, openAt, closeAt - openAt + 1)
        End If
        scanFrom = closeAt + 1
    Loop
    Phrase = Phrase & Mid$(phraseText, scanFrom)
End Function

' Deterministic tests turn the wall-clock timer off and drive PumpOnce
' themselves. Production leaves it on.
Public Sub AutoPump(ByVal pumpOn As Boolean)
    If Not IsFactory(Me) Then
        ReDimUI.AutoPump pumpOn
        Exit Sub
    End If
    mAutoPumpOff = Not pumpOn
End Sub

Friend Sub RequestPump()
    If Not IsFactory(Me) Then
        ReDimUI.RequestPump
        Exit Sub
    End If
    ' A timer armed while the workbook closes would call into unloaded code.
    If mCloseHeld Then Exit Sub
    If Not mAutoPumpOff Then RdxEnsurePump
End Sub

' True while any app still owns work the pump must drive.
Friend Function HasPendingWork() As Boolean
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        HasPendingWork = ReDimUI.HasPendingWork
        Exit Function
    End If
    EnsureFactory
    For Each appValue In mApps
        If appValue.HasAppWork Then
            HasPendingWork = True
            Exit Function
        End If
    Next appValue
End Function

Public Sub Shutdown()
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        ReDimUI.Shutdown
        Exit Sub
    End If
    EnsureFactory
    mCloseHeld = False
    RdxStopPump
    ClearKeyboardFocus
    ' Keys bound before a reset of the project, which this session never
    ' knew of, go back to Excel with the ones it bound itself.
    ReleaseRecordedKeys
    On Error Resume Next
    For Each appValue In mApps
        appValue.ReleaseAppResources
    Next appValue
    On Error GoTo 0
    Set mApps = New Collection
    ' A protected surface kept the typing keys when focus went above.
    RdxReleaseKeys
    ' Windows go with their apps; a rebuild would otherwise tab to them.
    Set mWindows = Nothing
    Set mNavStack = Nothing
    mActiveWindowId = vbNullString
    mPointerOverridden = False
    RefreshAccessKeys
    Set mSenderApp = Nothing
    Set mSenderComponent = Nothing
    ReleaseTextMeasure
End Sub

Public Property Get Version() As String
    Version = REDIM_VERSION
End Property

' ---------------------------------------------------------------
' Windows: sheets as forms, with navigation between them
' ---------------------------------------------------------------

' Shows the target window's sheet, then very-hides every other registered
' window sheet so app surfaces cannot be unhidden from the tab bar. Target
' first: Excel requires one visible sheet at all times. Ordinary sheets
' that are not registered windows are never touched. The previously active
' window goes on the back stack for NavigateBack.
Public Sub Navigate(ByVal targetAppId As String)
    If Not IsFactory(Me) Then
        ReDimUI.Navigate targetAppId
        Exit Sub
    End If
    NavigateCore targetAppId, True
End Sub

Public Function NavigateBack() As Boolean
    Dim previousId As String

    If Not IsFactory(Me) Then
        NavigateBack = ReDimUI.NavigateBack
        Exit Function
    End If
    EnsureFactory
    If mNavStack Is Nothing Then Exit Function
    If mNavStack.Count = 0 Then Exit Function
    previousId = CStr(mNavStack.Item(mNavStack.Count))
    mNavStack.Remove mNavStack.Count
    NavigateCore previousId, False
    NavigateBack = True
End Function

Public Property Get ActiveWindowId() As String
    If Not IsFactory(Me) Then
        ActiveWindowId = ReDimUI.ActiveWindowId
        Exit Property
    End If
    ActiveWindowId = mActiveWindowId
End Property

Private Sub NavigateCore(ByVal targetAppId As String, ByVal pushCurrent As Boolean)
    Dim targetApp As ReDimUI
    Dim priorApp As ReDimUI
    Dim windowId As Variant
    Dim windowApp As ReDimUI
    Dim previousId As String

    EnsureFactory
    Set targetApp = App(targetAppId)
    If Not targetApp.IsWindow Then
        RaiseError ERROR_INVALID_OPERATION, "Navigate", _
            "App '" & targetAppId & "' is not a window. Call AsWindow on it first."
    End If
    ' App ids ignore case; the windows list and the back stack hold each
    ' as it was mounted, so the target is compared in that spelling.
    targetAppId = targetApp.AppId
    ' The window shown already comes to the front, as after the user went
    ' to a sheet that is no window, and nothing else moves.
    If mActiveWindowId = targetAppId Then
        targetApp.Sheet.Visible = xlSheetVisible
        targetApp.Sheet.Activate
        Exit Sub
    End If
    previousId = mActiveWindowId
    targetApp.Sheet.Visible = xlSheetVisible
    targetApp.Sheet.Activate
    targetApp.ReassertCanvas
    For Each windowId In mWindows
        If CStr(windowId) <> targetAppId Then
            If TryGetObject(mApps, CStr(windowId), windowApp) Then
                On Error Resume Next
                windowApp.Sheet.Visible = xlSheetVeryHidden
                On Error GoTo 0
            End If
        End If
    Next windowId
    If LenB(previousId) > 0 Then
        If pushCurrent Then
            If mNavStack Is Nothing Then Set mNavStack = New Collection
            mNavStack.Add previousId
        End If
        If TryGetObject(mApps, previousId, priorApp) Then priorApp.InvokeHide
    End If
    mActiveWindowId = targetAppId
    For Each windowId In mWindows
        If TryGetObject(mApps, CStr(windowId), windowApp) Then
            windowApp.RefreshNavBar
        End If
    Next windowId
    ' The newly shown window may carry pump demand (sliders, spinners).
    RequestPump
    targetApp.InvokeShow
End Sub

Friend Function WindowIds() As Collection
    Dim windowId As Variant

    If Not IsFactory(Me) Then
        Set WindowIds = ReDimUI.WindowIds
        Exit Function
    End If
    EnsureFactory
    Set WindowIds = New Collection
    If mWindows Is Nothing Then Exit Function
    For Each windowId In mWindows
        WindowIds.Add CStr(windowId)
    Next windowId
End Function

Friend Sub RegisterWindow(ByVal targetAppId As String)
    Dim windowId As Variant

    If Not IsFactory(Me) Then
        ReDimUI.RegisterWindow targetAppId
        Exit Sub
    End If
    EnsureFactory
    If mWindows Is Nothing Then Set mWindows = New Collection
    For Each windowId In mWindows
        If CStr(windowId) = targetAppId Then Exit Sub
    Next windowId
    mWindows.Add targetAppId
End Sub

Friend Sub ForgetWindow(ByVal targetAppId As String)
    Dim idx As Long

    If Not IsFactory(Me) Then
        ReDimUI.ForgetWindow targetAppId
        Exit Sub
    End If
    EnsureFactory
    If mWindows Is Nothing Then Exit Sub
    For idx = mWindows.Count To 1 Step -1
        If CStr(mWindows.Item(idx)) = targetAppId Then mWindows.Remove idx
    Next idx
    If Not mNavStack Is Nothing Then
        For idx = mNavStack.Count To 1 Step -1
            If CStr(mNavStack.Item(idx)) = targetAppId Then
                mNavStack.Remove idx
            End If
        Next idx
    End If
    If mActiveWindowId = targetAppId Then mActiveWindowId = vbNullString
End Sub

Public Function ThemeLight() As ReDimUI
    Dim themeValue As ReDimUI

    Set themeValue = New ReDimUI
    themeValue.ConfigureTheme _
        RGB(33, 115, 70), RGB(255, 255, 255), _
        RGB(255, 255, 255), RGB(50, 49, 48), _
        RGB(237, 235, 233), RGB(120, 118, 116), _
        RGB(16, 124, 16), RGB(196, 43, 28), _
        RGB(225, 223, 221), RGB(250, 249, 248), _
        "Segoe UI", 11
    Set ThemeLight = themeValue
End Function

' White and yellow on black with white edges. Every pairing the
' controls draw clears WCAG AA, most by a wide margin; ContrastReport
' lists them.
Public Function ThemeHighContrast() As ReDimUI
    Dim themeValue As ReDimUI

    Set themeValue = New ReDimUI
    themeValue.ConfigureTheme _
        RGB(255, 255, 0), RGB(0, 0, 0), _
        RGB(0, 0, 0), RGB(255, 255, 255), _
        RGB(38, 38, 38), RGB(200, 200, 200), _
        RGB(0, 255, 0), RGB(255, 128, 128), _
        RGB(255, 255, 255), RGB(0, 0, 0), _
        "Segoe UI", 11
    Set ThemeHighContrast = themeValue
End Function

' The WCAG 2 contrast ratio of two RGB colors, from 1 (none) to 21
' (black on white). Text needs 4.5 (3 when large); the edges and
' accents that mark controls and their states need 3.
Public Function ContrastRatio(ByVal foreRgb As Long, ByVal backRgb As Long) As Double
    Dim foreLight As Double
    Dim backLight As Double

    foreLight = RelativeLuminance(foreRgb)
    backLight = RelativeLuminance(backRgb)
    If foreLight < backLight Then
        ContrastRatio = (backLight + 0.05) / (foreLight + 0.05)
    Else
        ContrastRatio = (foreLight + 0.05) / (backLight + 0.05)
    End If
End Function

Private Function RelativeLuminance(ByVal colorRgb As Long) As Double
    RelativeLuminance = 0.2126 * LinearChannel(colorRgb And &HFF&) _
        + 0.7152 * LinearChannel((colorRgb \ &H100&) And &HFF&) _
        + 0.0722 * LinearChannel((colorRgb \ &H10000) And &HFF&)
End Function

Private Function LinearChannel(ByVal channelValue As Long) As Double
    Dim fraction As Double

    fraction = channelValue / 255#
    If fraction <= 0.04045 Then
        LinearChannel = fraction / 12.92
    Else
        LinearChannel = ((fraction + 0.055) / 1.055) ^ 2.4
    End If
End Function

' One line per color pairing the controls draw: its contrast ratio, the
' ratio it needs, and pass or fail. Text pairs need 4.5:1; field edges
' and the accent that marks states need 3:1. Ratios are truncated, so a
' listed ratio never rounds up past a threshold it misses.
Public Function ContrastReport() As String
    RequireRole ROLE_THEME, "ContrastReport"
    ContrastReport = _
        ContrastLine("Body text", "OnSurface on Surface", _
            mThemeOnSurface, mThemeSurface, 4.5) & vbLf & _
        ContrastLine("Canvas text", "OnSurface on Canvas", _
            mThemeOnSurface, mThemeCanvas, 4.5) & vbLf & _
        ContrastLine("Primary button", "OnPrimary on Primary", _
            mThemeOnPrimary, mThemePrimary, 4.5) & vbLf & _
        ContrastLine("Success button", "OnPrimary on Success", _
            mThemeOnPrimary, mThemeSuccess, 4.5) & vbLf & _
        ContrastLine("Danger button", "OnPrimary on Danger", _
            mThemeOnPrimary, mThemeDanger, 4.5) & vbLf & _
        ContrastLine("Warning button", "OnPrimary on Warning", _
            mThemeOnPrimary, WarningColor, 4.5) & vbLf & _
        ContrastLine("Error text", "Danger on Canvas", _
            mThemeDanger, mThemeCanvas, 4.5) & vbLf & _
        ContrastLine("Muted fill text", "OnSurface on Muted", _
            mThemeOnSurface, mThemeMuted, 4.5) & vbLf & _
        ContrastLine("Secondary text", "OnMuted on Surface", _
            mThemeOnMuted, mThemeSurface, 4.5) & vbLf & _
        ContrastLine("Field edge", "Border on Surface", _
            mThemeBorder, mThemeSurface, 3) & vbLf & _
        ContrastLine("Accent", "Primary on Surface", _
            mThemePrimary, mThemeSurface, 3)
End Function

Private Function ContrastLine( _
    ByVal pairName As String, _
    ByVal pairColors As String, _
    ByVal foreRgb As Long, _
    ByVal backRgb As Long, _
    ByVal neededRatio As Double _
) As String
    Dim shownRatio As Double

    shownRatio = Int(ContrastRatio(foreRgb, backRgb) * 100) / 100
    ContrastLine = pairName & " (" & pairColors & "): " & _
        Format$(shownRatio, "0.00") & ":1, needs " & _
        Format$(neededRatio, "0.0") & ":1, " & _
        IIf(shownRatio >= neededRatio, "pass", "fail")
End Function

Public Function ThemeDark() As ReDimUI
    Dim themeValue As ReDimUI

    Set themeValue = New ReDimUI
    themeValue.ConfigureTheme _
        RGB(70, 160, 105), RGB(24, 24, 24), _
        RGB(50, 49, 48), RGB(243, 242, 241), _
        RGB(72, 70, 68), RGB(180, 178, 176), _
        RGB(108, 203, 95), RGB(241, 112, 123), _
        RGB(96, 94, 92), RGB(32, 31, 30), _
        "Segoe UI", 11
    Set ThemeDark = themeValue
End Function

' The Windows look: the dark theme while Windows apps use dark mode and
' the light one otherwise, with the Windows accent color as the primary,
' moved until it reads, 3:1 against the surface and 4.5:1 under its ink.
Public Function ThemeSystem() As ReDimUI
    Dim darkOn As Boolean
    Dim accentRgb As Long
    Dim themeValue As ReDimUI

    If Not IsFactory(Me) Then
        Set ThemeSystem = ReDimUI.ThemeSystem
        Exit Function
    End If
    ReadSystemLook darkOn, accentRgb
    If darkOn Then
        Set themeValue = ThemeDark
    Else
        Set themeValue = ThemeLight
    End If
    If accentRgb >= 0 Then
        themeValue.WithPrimary ReadableAccent(accentRgb, themeValue.SurfaceColor, _
            themeValue.OnPrimaryColor, darkOn), themeValue.OnPrimaryColor
    End If
    Set ThemeSystem = themeValue
End Function

' The accent moved toward black on a light surface, or white on a dark
' one, a tenth at a time, until it clears 3:1 against the surface and
' 4.5:1 under its ink.
Private Function ReadableAccent( _
    ByVal accentRgb As Long, _
    ByVal surfaceRgb As Long, _
    ByVal inkRgb As Long, _
    ByVal darkOn As Boolean _
) As Long
    Dim stepNo As Long
    Dim towardRgb As Long

    If darkOn Then
        towardRgb = RGB(255, 255, 255)
    Else
        towardRgb = RGB(0, 0, 0)
    End If
    ReadableAccent = accentRgb
    For stepNo = 1 To 20
        If ContrastRatio(ReadableAccent, surfaceRgb) >= 3 _
            And ContrastRatio(inkRgb, ReadableAccent) >= 4.5 Then Exit Function
        ReadableAccent = BlendRgb(ReadableAccent, towardRgb, 0.1)
    Next stepNo
End Function

' Dark mode and the accent from the user's Windows settings: light with no
' accent where the registry holds neither.
Private Sub ReadSystemLook(ByRef darkOn As Boolean, ByRef accentRgb As Long)
    Dim lightFlag As Long
    Dim accentValue As Long

    If mSystemLookOverride <> 0 Then
        darkOn = (mSystemLookOverride = 2)
        accentRgb = mSystemAccentOverride
        Exit Sub
    End If
    darkOn = False
    If RegistryDword(REG_ROOT_USER, _
        "Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", _
        "AppsUseLightTheme", lightFlag) Then darkOn = (lightFlag = 0)
    accentRgb = -1
    If RegistryDword(REG_ROOT_USER, "Software\Microsoft\Windows\DWM", _
        "AccentColor", accentValue) Then accentRgb = accentValue And &HFFFFFF
End Sub

Private Function RegistryDword( _
    ByVal rootKey As Long, _
    ByVal subKeyPath As String, _
    ByVal entryName As String, _
    ByRef dwordValue As Long _
) As Boolean
    Dim readValue As Long
    Dim dataSize As Long

    dataSize = 4
    RegistryDword = (RegGetValueW(CLngPtr(rootKey), StrPtr(subKeyPath), _
        StrPtr(entryName), REG_TYPE_DWORD, 0, VarPtr(readValue), VarPtr(dataSize)) = 0)
    If RegistryDword Then dwordValue = readValue
End Function

Private Function RegistryValueExists( _
    ByVal rootKey As Long, _
    ByVal subKeyPath As String, _
    ByVal entryName As String _
) As Boolean
    RegistryValueExists = (RegGetValueW(CLngPtr(rootKey), StrPtr(subKeyPath), _
        StrPtr(entryName), REG_TYPE_ANY, 0, 0, 0) = 0)
End Function

' Test seam: the look ThemeSystem reads in place of Windows until
' cleared, with accentRgb -1 for no accent.
Friend Sub OverrideSystemLook(ByVal darkOn As Boolean, ByVal accentRgb As Long)
    If Not IsFactory(Me) Then
        ReDimUI.OverrideSystemLook darkOn, accentRgb
        Exit Sub
    End If
    If darkOn Then
        mSystemLookOverride = 2
    Else
        mSystemLookOverride = 1
    End If
    mSystemAccentOverride = accentRgb
End Sub

Friend Sub ClearSystemLookOverride()
    If Not IsFactory(Me) Then
        ReDimUI.ClearSystemLookOverride
        Exit Sub
    End If
    mSystemLookOverride = 0
End Sub

' Re-themes the apps that follow the Windows look when it changed, dark
' mode or the accent. The registry is read at most every two seconds
' unless forced, and only while some app follows.
' The palette key: opens the palette of the app on the active sheet.
Friend Sub OpenPaletteOnActiveSheet()
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        ReDimUI.OpenPaletteOnActiveSheet
        Exit Sub
    End If
    If mApps Is Nothing Then Exit Sub
    For Each appValue In mApps
        If appValue.PaletteOn Then
            If appValue.Sheet Is ActiveSheet Then
                appValue.OpenCommandPalette
                Exit Sub
            End If
        End If
    Next appValue
End Sub

' The palette field's pick: the app whose palette is open runs it.
Friend Sub RunPalettePick()
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        ReDimUI.RunPalettePick
        Exit Sub
    End If
    If mApps Is Nothing Then Exit Sub
    For Each appValue In mApps
        If appValue.PaletteOpen Then
            appValue.RunPaletteEntry
            Exit Sub
        End If
    Next appValue
End Sub

Friend Sub CheckSystemLook(Optional ByVal forceRead As Boolean = False)
    Dim appValue As ReDimUI
    Dim nowMs As LongLong
    Dim lookKey As String
    Dim darkOn As Boolean
    Dim accentRgb As Long

    If Not IsFactory(Me) Then
        ReDimUI.CheckSystemLook forceRead
        Exit Sub
    End If
    If mApps Is Nothing Then Exit Sub
    nowMs = GetTickCount64()
    If Not forceRead Then
        If nowMs - mSystemLookCheckedMs < SYSTEM_LOOK_CHECK_MS Then Exit Sub
    End If
    mSystemLookCheckedMs = nowMs
    For Each appValue In mApps
        If appValue.FollowsSystemTheme Then
            If LenB(lookKey) = 0 Then
                ReadSystemLook darkOn, accentRgb
                lookKey = CStr(darkOn) & ":" & CStr(accentRgb)
            End If
            ' A re-render that fails counts as a fault, and the apps after
            ' it still follow: sheet events run this, where the raise
            ' stopped in VBA's own dialog and left the rest on the old look.
            On Error Resume Next
            appValue.MatchSystemLook lookKey
            If Err.Number <> 0 Then
                Err.Clear
                NoteTickFault
            End If
            On Error GoTo 0
        End If
    Next appValue
End Sub

' The Windows icon font: Segoe Fluent Icons where Windows 11 installed
' it, and Segoe MDL2 Assets, which Windows 10 and 11 both carry,
' otherwise.
Public Property Get IconFont() As String
    If Not IsFactory(Me) Then
        IconFont = ReDimUI.IconFont
        Exit Property
    End If
    If LenB(mIconFontName) = 0 Then
        If RegistryValueExists(REG_ROOT_MACHINE, _
            "SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts", _
            "Segoe Fluent Icons (TrueType)") Then
            mIconFontName = "Segoe Fluent Icons"
        Else
            mIconFontName = "Segoe MDL2 Assets"
        End If
    End If
    IconFont = mIconFontName
End Property

' The character that draws a named icon in IconFont, for text of your
' own; one character passes through as itself.
Public Function IconGlyph(ByVal iconName As String) As String
    Dim codePoint As Long

    If Len(iconName) = 1 Then
        IconGlyph = iconName
        Exit Function
    End If
    codePoint = IconCodePoint(iconName)
    If codePoint = 0 Then
        RaiseError ERROR_INVALID_ARGUMENT, "IconGlyph", _
            "No icon is named '" & iconName & "'; IconNames lists them."
    End If
    IconGlyph = ChrW(codePoint)
End Function

' Every icon name, in the order the API guide lists them.
Public Function IconNames() As String
    IconNames = "Add, Remove, Delete, Edit, Save, Search, Filter, Sort, Settings, " & _
        "Refresh, Sync, Close, Check, More, Menu, ChevronDown, ChevronUp, " & _
        "ChevronLeft, ChevronRight, ArrowUp, ArrowDown, Back, Forward, Home, " & _
        "Calendar, Clock, Info, Warning, Error, Help, Download, Upload, Share, " & _
        "Send, Mail, Phone, Person, People, Lock, Unlock, Star, StarFill, " & _
        "Heart, HeartFill, Flag, Tag, Pin, View, Copy, Paste, Cut, Undo, Redo, " & _
        "Play, Pause, Stop, Folder, Document, Print, Attach, Link, Globe, " & _
        "Cloud, Camera, Library, Shop, ZoomIn, ZoomOut, List, Keyboard, Power"
End Function

' Code points in Segoe MDL2 Assets, which Segoe Fluent Icons keeps.
Private Function IconCodePoint(ByVal iconName As String) As Long
    Select Case LCase$(iconName)
        Case "add": IconCodePoint = &HE710&
        Case "remove": IconCodePoint = &HE738&
        Case "delete": IconCodePoint = &HE74D&
        Case "edit": IconCodePoint = &HE70F&
        Case "save": IconCodePoint = &HE74E&
        Case "search": IconCodePoint = &HE721&
        Case "filter": IconCodePoint = &HE71C&
        Case "sort": IconCodePoint = &HE8CB&
        Case "settings": IconCodePoint = &HE713&
        Case "refresh": IconCodePoint = &HE72C&
        Case "sync": IconCodePoint = &HE895&
        Case "close": IconCodePoint = &HE711&
        Case "check": IconCodePoint = &HE73E&
        Case "more": IconCodePoint = &HE712&
        Case "menu": IconCodePoint = &HE700&
        Case "chevrondown": IconCodePoint = &HE70D&
        Case "chevronup": IconCodePoint = &HE70E&
        Case "chevronleft": IconCodePoint = &HE76B&
        Case "chevronright": IconCodePoint = &HE76C&
        Case "arrowup": IconCodePoint = &HE74A&
        Case "arrowdown": IconCodePoint = &HE74B&
        Case "back": IconCodePoint = &HE72B&
        Case "forward": IconCodePoint = &HE72A&
        Case "home": IconCodePoint = &HE80F&
        Case "calendar": IconCodePoint = &HE787&
        Case "clock": IconCodePoint = &HE823&
        Case "info": IconCodePoint = &HE946&
        Case "warning": IconCodePoint = &HE7BA&
        Case "error": IconCodePoint = &HE783&
        Case "help": IconCodePoint = &HE897&
        Case "download": IconCodePoint = &HE896&
        Case "upload": IconCodePoint = &HE898&
        Case "share": IconCodePoint = &HE72D&
        Case "send": IconCodePoint = &HE724&
        Case "mail": IconCodePoint = &HE715&
        Case "phone": IconCodePoint = &HE717&
        Case "person": IconCodePoint = &HE77B&
        Case "people": IconCodePoint = &HE716&
        Case "lock": IconCodePoint = &HE72E&
        Case "unlock": IconCodePoint = &HE785&
        Case "star": IconCodePoint = &HE734&
        Case "starfill": IconCodePoint = &HE735&
        Case "heart": IconCodePoint = &HEB51&
        Case "heartfill": IconCodePoint = &HEB52&
        Case "flag": IconCodePoint = &HE7C1&
        Case "tag": IconCodePoint = &HE8EC&
        Case "pin": IconCodePoint = &HE718&
        Case "view": IconCodePoint = &HE890&
        Case "copy": IconCodePoint = &HE8C8&
        Case "paste": IconCodePoint = &HE77F&
        Case "cut": IconCodePoint = &HE8C6&
        Case "undo": IconCodePoint = &HE7A7&
        Case "redo": IconCodePoint = &HE7A6&
        Case "play": IconCodePoint = &HE768&
        Case "pause": IconCodePoint = &HE769&
        Case "stop": IconCodePoint = &HE71A&
        Case "folder": IconCodePoint = &HE8B7&
        Case "document": IconCodePoint = &HE8A5&
        Case "print": IconCodePoint = &HE749&
        Case "attach": IconCodePoint = &HE723&
        Case "link": IconCodePoint = &HE71B&
        Case "globe": IconCodePoint = &HE774&
        Case "cloud": IconCodePoint = &HE753&
        Case "camera": IconCodePoint = &HE722&
        Case "library": IconCodePoint = &HE8F1&
        Case "shop": IconCodePoint = &HE719&
        Case "zoomin": IconCodePoint = &HE8A3&
        Case "zoomout": IconCodePoint = &HE71F&
        Case "list": IconCodePoint = &HE8FD&
        Case "keyboard": IconCodePoint = &HE765&
        Case "power": IconCodePoint = &HE7E8&
    End Select
End Function

' =====================================================================
' App configuration and surface
' =====================================================================

Friend Sub ConfigureApp(ByVal targetAppId As String, ByVal hostSheet As Worksheet)
    mRole = ROLE_APP
    mAppId = targetAppId
    Set mSheet = hostSheet
    Set mComponents = New Collection
    Set mComponentOrder = New Collection
    Set mStateValues = New Collection
    Set mStateKeys = New Collection
    Set mStateHandlers = New Collection
    Set mDirtyIds = New Collection
    Set mDrawnShapes = New Collection
    mSurfaceFresh = Not SheetHoldsPrefix(hostSheet, SHAPE_PREFIX & targetAppId & "_")
    Set mAsyncOps = New Collection
    Set mJobs = New Collection
    Set mTheme = ReDimUI.ThemeLight
End Sub

' Mount of an app already mounted: its own sheet fetches it. Another
' sheet while the app's is still open raises, where the app drew over the
' new sheet and left a live copy on the old, which Render and Unmount
' never reached again. A sheet standing in for one since deleted or closed
' takes the app, which knows nothing of it yet: the next Render draws
' there as a first one.
Friend Sub RebindSheet(ByVal hostSheet As Worksheet)
    RequireRole ROLE_APP, "RebindSheet"
    If hostSheet Is mSheet Then Exit Sub
    If SheetStillOpen(mSheet) Then
        If SameSheet(hostSheet, mSheet) Then Exit Sub
        RaiseError ERROR_INVALID_OPERATION, "Mount", _
            "App '" & mAppId & "' is mounted on sheet '" & mSheet.Name & _
            "'; Unmount it before mounting it on sheet '" & hostSheet.Name & _
            "', or give that app another id."
    End If
    Set mSheet = hostSheet
    Set mDrawnShapes = New Collection
    mSurfaceFresh = Not SheetHoldsPrefix(hostSheet, SHAPE_PREFIX & mAppId & "_")
    mSurfaceProtected = False
    mRendered = False
End Sub

' Whether a sheet can still be reached: one deleted, or in a workbook
' since closed, raises when asked its name.
Private Function SheetStillOpen(ByVal someSheet As Worksheet) As Boolean
    If someSheet Is Nothing Then Exit Function
    On Error GoTo Gone
    SheetStillOpen = (LenB(someSheet.Name) > 0)
Gone:
End Function

' Whether two sheet references name one sheet: its workbook and its name.
Private Function SameSheet(ByVal sheetA As Worksheet, ByVal sheetB As Worksheet) As Boolean
    On Error GoTo Unreadable
    SameSheet = (StrComp(sheetA.Parent.FullName, sheetB.Parent.FullName, vbTextCompare) = 0 _
        And StrComp(sheetA.Name, sheetB.Name, vbTextCompare) = 0)
Unreadable:
End Function

Public Property Get AppId() As String
    RequireRole ROLE_APP, "AppId"
    AppId = mAppId
End Property

Public Property Get Sheet() As Worksheet
    RequireRole ROLE_APP, "Sheet"
    Set Sheet = mSheet
End Property

Public Function Button(ByVal targetComponentId As String) As ReDimUI
    Set Button = GetOrCreateComponent(targetComponentId, KIND_BUTTON)
End Function

Public Function Label(ByVal targetComponentId As String) As ReDimUI
    Set Label = GetOrCreateComponent(targetComponentId, KIND_LABEL)
End Function

Public Function Card(ByVal targetComponentId As String) As ReDimUI
    Set Card = GetOrCreateComponent(targetComponentId, KIND_CARD)
End Function

Public Function Spinner(ByVal targetComponentId As String) As ReDimUI
    Set Spinner = GetOrCreateComponent(targetComponentId, KIND_SPINNER)
End Function

Public Function ProgressBar(ByVal targetComponentId As String) As ReDimUI
    Set ProgressBar = GetOrCreateComponent(targetComponentId, KIND_PROGRESS)
End Function

Public Function Toggle(ByVal targetComponentId As String) As ReDimUI
    Set Toggle = GetOrCreateComponent(targetComponentId, KIND_TOGGLE)
End Function

' Drawn picker: face, caret, and option list in the app font. Text is
' the placeholder shown while nothing is selected, and Value(0) returns
' to it. The list windows to ListRows rows (eight by default).
Public Function SelectBox(ByVal targetComponentId As String) As ReDimUI
    Set SelectBox = GetOrCreateComponent(targetComponentId, KIND_SELECT)
End Function

' Drawn checkbox: themed box, check glyph, and caption. Click the box or
' the caption to toggle.
Public Function TickBox(ByVal targetComponentId As String) As ReDimUI
    Set TickBox = GetOrCreateComponent(targetComponentId, KIND_TICKBOX)
End Function

' Drawn dual listbox (transfer list): two panels with move buttons between
' them. Items feeds the available side, ChosenFrom the chosen side; click a
' row to select it, then move one (>, <) or all (>>, <<). WritesTo carries
' the chosen items joined with ", "; OnChange fires once per user transfer.
Public Function TransferList(ByVal targetComponentId As String) As ReDimUI
    Set TransferList = GetOrCreateComponent(targetComponentId, KIND_TRANSFER)
End Function

' Drawn checkbox list: one box-and-caption row per item, any number
' checked, with a select-all header row (tri-state box: empty, check,
' dash for mixed) on by default. Box and caption both toggle their row.
' WritesTo carries the checked items joined with ", "; OnChange fires
' once per user toggle, including the select-all bulk toggle.
Public Function CheckList(ByVal targetComponentId As String) As ReDimUI
    Set CheckList = GetOrCreateComponent(targetComponentId, KIND_CHECKLIST)
End Function

' Drawn image: a rounded rectangle whose fill is the picture, so corners,
' geometry, adoption, and clicks behave like every other control and the
' picture embeds in the workbook. Source takes a file path (no URLs);
' the image stretches to the declared rectangle; a missing file renders
' a themed placeholder, but an already-embedded picture is kept even if
' its source file has since gone away.
Public Function Image(ByVal targetComponentId As String) As ReDimUI
    Set Image = GetOrCreateComponent(targetComponentId, KIND_IMAGE)
End Function

' A loading placeholder: a muted block, or with SkeletonLines the bars of
' the text it stands in for, pulsing gently unless motion is reduced.
' Hide it and show the content when the data arrives.
Public Function Skeleton(ByVal targetComponentId As String) As ReDimUI
    Set Skeleton = GetOrCreateComponent(targetComponentId, KIND_SKELETON)
End Function

' A tab strip: one tab per item, the shown tab in bold over an accent
' bar. Controls join a tab's panel with OnTab and show only while their
' tab is the one shown.
Public Function Tabs(ByVal targetComponentId As String) As ReDimUI
    Set Tabs = GetOrCreateComponent(targetComponentId, KIND_TABS)
End Function

' A date field: its face shows the date picked, and a click opens a month
' calendar under it to pick another. WritesTo writes a Date.
Public Function DatePicker(ByVal targetComponentId As String) As ReDimUI
    Set DatePicker = GetOrCreateComponent(targetComponentId, KIND_DATE)
End Function

' A data table: a header row whose cells sort by their column, rows that
' page within the table's height, and one selected row.
Public Function Table(ByVal targetComponentId As String) As ReDimUI
    Set Table = GetOrCreateComponent(targetComponentId, KIND_TABLE)
End Function

' A small pill holding a count or a status word, in the primary color
' unless a variant says otherwise; it widens to its text.
Public Function Badge(ByVal targetComponentId As String) As ReDimUI
    Set Badge = GetOrCreateComponent(targetComponentId, KIND_BADGE)
End Function

' A small trend line through a series of numbers, with a dot on the
' last, in the primary color unless a variant says otherwise.
Public Function Sparkline(ByVal targetComponentId As String) As ReDimUI
    Set Sparkline = GetOrCreateComponent(targetComponentId, KIND_SPARKLINE)
End Function

' A layout container: controls that join it with InStack flow down it in
' the order they joined, or across it with Across, Gap points apart, and
' one that hides gives its place to the next. A caption above a control
' and the note row under a field count in the flow. The stack's height
' follows its content, and so does its width across or when it is 0.
Public Function Stack(ByVal targetComponentId As String) As ReDimUI
    Set Stack = GetOrCreateComponent(targetComponentId, KIND_STACK)
End Function

' A collapsible section: a header whose chevron opens and closes the
' controls that join it with InExpander. Closed, they hide, and in a
' stack the controls after them move up.
Public Function Expander(ByVal targetComponentId As String) As ReDimUI
    Set Expander = GetOrCreateComponent(targetComponentId, KIND_EXPANDER)
End Function

' A button whose click drops a menu of commands, each added with
' AddCommand: a pick runs the command's handler, and the button keeps
' its own text. It shares the drop list's keys, windowing, group
' headers, and disabled items.
Public Function MenuButton(ByVal targetComponentId As String) As ReDimUI
    Set MenuButton = GetOrCreateComponent(targetComponentId, KIND_SELECT)
    MenuButton.MarkMenu
End Function

' Drawn single-select option rows. Items supplies the rows, Value the
' selected index, and WritesTo receives the selected item's text.
Public Function RadioGroup(ByVal targetComponentId As String) As ReDimUI
    Set RadioGroup = GetOrCreateComponent(targetComponentId, KIND_RADIO)
End Function

' Drawn numeric control: minus and plus around a value face, honoring
' SliderRange. Shapes cannot report click coordinates, so a drag-thumb
' slider cannot be drawn honestly; stepped entry can.
Public Function Stepper(ByVal targetComponentId As String) As ReDimUI
    Set Stepper = GetOrCreateComponent(targetComponentId, KIND_STEPPER)
End Function

' Drawn slider, click-to-set: the click position is mapped back into sheet
' points by inverting PointsToScreenPixels, then snapped to SliderRange.
' Loop-free by design; nothing in ReDim may block the pump.
Public Function SlideBar(ByVal targetComponentId As String) As ReDimUI
    Set SlideBar = GetOrCreateComponent(targetComponentId, KIND_SLIDEBAR)
End Function

' Editable combo: a text face with a caret and a drawn, windowed option
' list. A float combo (AtRect) filters live as keys arrive. A cell-backed
' combo (At) filters at the moments Excel grants, because edit mode
' pauses all VBA: committing with Enter auto-suggests matches (an exact
' match simply takes it). A picked item reopens onto the whole list
' until the text is edited. Free text is always allowed.
Public Function ComboBox(ByVal targetComponentId As String) As ReDimUI
    Set ComboBox = GetOrCreateComponent(targetComponentId, KIND_COMBO)
End Function

Public Function TextInput(ByVal targetComponentId As String) As ReDimUI
    Set TextInput = GetOrCreateComponent(targetComponentId, KIND_INPUT)
End Function

' Transient notification card with a close button. Expires on the pump
' after ttlMs, or when clicked. Without ttlMs it stays long enough to
' read: three seconds plus 60 ms a character, from four seconds to
' twelve. Primary, Success, Warning, and Danger give it an info,
' success, warning, or error tone: an icon and a matching edge.
Public Function Toast( _
    ByVal messageText As String, _
    Optional ByVal ttlMs As Long = 0 _
) As ReDimUI
    Dim toastValue As ReDimUI

    RequireRole ROLE_APP, "Toast"
    If ttlMs <= 0 Then
        ttlMs = 3000 + 60 * Len(messageText)
        If ttlMs < 4000 Then ttlMs = 4000
        If ttlMs > 12000 Then ttlMs = 12000
    End If
    ' A toast takes the next number no component holds, so an app's own
    ' "toast_1" is never mistaken for one.
    Do
        mToastCounter = mToastCounter + 1
    Loop While TryGetComponent("toast_" & mToastCounter, toastValue)
    Set toastValue = GetOrCreateComponent("toast_" & mToastCounter, KIND_TOAST)
    toastValue.ConfigureToast messageText, ttlMs, NextToastSlot()
    ' Inside BeginUpdate the toast draws with the batch at EndUpdate,
    ' where flushing here drew the batch's changes half done.
    NotifyComponentTouched toastValue.ComponentId
    ReDimUI.RequestPump
    Set Toast = toastValue
End Function

' Pins the toast tray's top-left to a range anchor instead of the default
' rail beside the app content.
Public Function ToastTray(ByVal rangeAddress As String) As ReDimUI
    RequireRole ROLE_APP, "ToastTray"
    mToastTrayAnchor = rangeAddress
    Set ToastTray = Me
End Function

Friend Function ToastTrayOrigin( _
    ByRef originLeft As Double, _
    ByRef originTop As Double _
) As Boolean
    Dim anchorRange As Range

    If LenB(mToastTrayAnchor) = 0 Then Exit Function
    On Error Resume Next
    Set anchorRange = mSheet.Range(mToastTrayAnchor)
    On Error GoTo 0
    If anchorRange Is Nothing Then Exit Function
    originLeft = anchorRange.Left
    originTop = anchorRange.Top
    ToastTrayOrigin = True
End Function

' The tray origin is sticky while any toast is alive: survivors and
' newcomers must share one column, so the origin computed by the toast
' that opened the tray is reused until the tray empties. Recomputing per
' spawn let scroll, zoom, and content-bounds shifts move the rail
' mid-stream, landing a new toast on top of live ones. The claimant is
' excluded from the liveness scan because it is already registered by
' the time it asks.
Friend Function ActiveToastRail( _
    ByVal claimantId As String, _
    ByRef originLeft As Double, _
    ByRef originTop As Double _
) As Boolean
    Dim componentValue As ReDimUI

    If Not mToastRailStored Then Exit Function
    For Each componentValue In mComponents
        If componentValue.IsPendingToast Then
            If componentValue.ComponentId <> claimantId Then
                originLeft = mToastRailLeft
                originTop = mToastRailTop
                ActiveToastRail = True
                Exit Function
            End If
        End If
    Next componentValue
End Function

Friend Sub RecordToastRail( _
    ByVal originLeft As Double, _
    ByVal originTop As Double _
)
    mToastRailLeft = originLeft
    mToastRailTop = originTop
    mToastRailStored = True
End Sub

' The lowest edge any live toast currently reaches, glides included. -1
' when the tray is otherwise empty.
Friend Function MaxToastVisualBottom(ByVal claimantId As String) As Double
    Dim componentValue As ReDimUI

    MaxToastVisualBottom = -1
    For Each componentValue In mComponents
        If componentValue.IsPendingToast Then
            If componentValue.ComponentId <> claimantId Then
                If componentValue.ToastVisualTop + componentValue.ToastHeight _
                    > MaxToastVisualBottom Then
                    MaxToastVisualBottom = componentValue.ToastVisualTop _
                        + componentValue.ToastHeight
                End If
            End If
        End If
    Next componentValue
End Function

' Lowest slot not held by a live toast, so slot one is reused the moment the
' previous toast expires instead of the stack growing downward forever.
Private Function NextToastSlot() As Long
    Dim componentValue As ReDimUI
    Dim candidate As Long
    Dim taken As Boolean

    For candidate = 1 To mComponents.Count + 1
        taken = False
        For Each componentValue In mComponents
            If componentValue.ToastSlot = candidate Then
                taken = True
                Exit For
            End If
        Next componentValue
        If Not taken Then
            NextToastSlot = candidate
            Exit Function
        End If
    Next candidate
    NextToastSlot = 1
End Function

' Shapes-only modal: a click-swallowing dim overlay plus a centered card
' with OK and optional Cancel buttons. No UserForms. The buttons read
' the OK and Cancel UI texts unless given words; "" for cancelText
' leaves Cancel out.
Public Sub Confirm( _
    ByVal titleText As String, _
    ByVal messageText As String, _
    Optional ByVal okProc As String, _
    Optional ByVal cancelProc As String, _
    Optional ByVal okText As Variant, _
    Optional ByVal cancelText As Variant _
)
    Dim viewLeft As Double
    Dim viewTop As Double
    Dim viewWidth As Double
    Dim viewHeight As Double
    Dim cardLeft As Double
    Dim cardTop As Double
    Dim okWords As String
    Dim cancelWords As String
    Dim asked As Variant
    Dim waiting As Variant

    RequireRole ROLE_APP, "Confirm"
    ' A dialog asked for while one waits, as a toast's action, an op's
    ' outcome, or a job can ask, waits its turn: shown over the first, it
    ' took the first's buttons, and neither of its handlers ever ran. The
    ' same dialog asked again draws in place, its handlers the same, and
    ' one already waiting its turn is not asked twice.
    asked = Array(titleText, messageText, okProc, cancelProc, okText, cancelText)
    If ModalUp() And Not SameConfirm(asked, mModalShowing) Then
        If mModalQueue Is Nothing Then Set mModalQueue = New Collection
        For Each waiting In mModalQueue
            If SameConfirm(asked, waiting) Then Exit Sub
        Next waiting
        mModalQueue.Add asked
        Exit Sub
    End If
    mModalShowing = asked
    If IsMissing(okText) Then
        okWords = Phrase(UI_OK)
    Else
        okWords = CStr(okText)
    End If
    If IsMissing(cancelText) Then
        cancelWords = Phrase(UI_CANCEL)
    Else
        cancelWords = CStr(cancelText)
    End If
    ResolveViewport viewLeft, viewTop, viewWidth, viewHeight
    cardLeft = viewLeft + (viewWidth - 340) / 2
    cardTop = viewTop + (viewHeight - 150) / 2
    BeginUpdate
    mDrawingChrome = True
    ' The dim sheet runs from the origin to one viewport past the visible
    ' area, so ordinary scrolling while the modal is up stays covered.
    GetOrCreateComponent("mdl_ov", KIND_OVERLAY) _
        .AtRect(0, 0, viewLeft + viewWidth * 2, viewTop + viewHeight * 2) _
        .Visible True
    Card("mdl_card").AtRect(cardLeft, cardTop, 340, 150) _
        .Text(titleText & vbLf & vbLf & messageText).Visible True
    Button("mdl_ok").AtRect(cardLeft + 340 - 200, cardTop + 150 - 44, 90, 30) _
        .Text(okWords).Primary.Visible True
    Button("mdl_ok").OnClick okProc
    Component("mdl_ok").MarkCloseModalOnClick
    Button("mdl_cancel").AtRect(cardLeft + 340 - 102, cardTop + 150 - 44, 90, 30) _
        .Text(cancelWords).Secondary.Visible(LenB(cancelWords) > 0)
    Button("mdl_cancel").OnClick cancelProc
    Component("mdl_cancel").MarkCloseModalOnClick
    mDrawingChrome = False
    EndUpdate
    If Not mRendered Then Render
    RaiseModalZOrder
    ' The dialog takes the keys: OK holds focus, Tab stays among its
    ' buttons, Enter confirms, and Esc cancels. A dialog shown over one
    ' already open keeps the control that held focus before the first.
    ' The palette closes under a dialog, and the control it would have
    ' given the keys back to takes them after the answer.
    If ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId) Then
        If ReDimUI.FocusedComponentId = PALETTE_FIELD_ID Then
            mFocusBeforeModal = mFocusBeforePalette
        ElseIf Not IsDialogPart(ReDimUI.FocusedComponentId) Then
            mFocusBeforeModal = ReDimUI.FocusedComponentId
        End If
    Else
        mFocusBeforeModal = vbNullString
    End If
    Component("mdl_ok").TakeFocus Me, False
End Sub

Public Sub CloseModal()
    RequireRole ROLE_APP, "CloseModal"
    HideModal
    ShowQueuedConfirm
End Sub

' Whether two Confirm requests ask the same: the same words and handlers,
' a word left out on both.
Private Function SameConfirm(ByRef firstAsked As Variant, ByRef secondAsked As Variant) As Boolean
    Dim partNo As Long

    If Not IsArrayValue(firstAsked) Or Not IsArrayValue(secondAsked) Then Exit Function
    For partNo = 0 To 5
        If IsMissing(firstAsked(partNo)) Or IsMissing(secondAsked(partNo)) Then
            If Not (IsMissing(firstAsked(partNo)) And IsMissing(secondAsked(partNo))) Then
                Exit Function
            End If
        ElseIf CStr(firstAsked(partNo)) <> CStr(secondAsked(partNo)) Then
            Exit Function
        End If
    Next partNo
    SameConfirm = True
End Function

' The next Confirm that waited its turn, once no dialog is up. A dialog
' button's click shows it after the button's handler, so a dialog the
' handler puts up in reply comes first.
Friend Sub ShowQueuedConfirm()
    Dim asked As Variant

    RequireRole ROLE_APP, "ShowQueuedConfirm"
    If mModalQueue Is Nothing Then Exit Sub
    If mModalQueue.Count = 0 Or ModalUp() Then Exit Sub
    asked = mModalQueue.Item(1)
    mModalQueue.Remove 1
    Confirm asked(0), asked(1), asked(2), asked(3), asked(4), asked(5)
End Sub

' Takes the dialog down and gives focus back to the control that held it
' before the dialog.
Friend Sub HideModal()
    Dim heldByDialog As Boolean
    Dim modalId As Variant

    RequireRole ROLE_APP, "HideModal"
    heldByDialog = IsDialogPart(ReDimUI.FocusedComponentId) _
        And ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId)
    BeginUpdate
    For Each modalId In ModalPartIds()
        HideIfExists CStr(modalId)
    Next modalId
    EndUpdate
    ' Focus goes back to the control that held it before the dialog.
    If heldByDialog Then
        If ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId) Then
            ReDimUI.ClearKeyboardFocus
        End If
        ReturnFocusTo mFocusBeforeModal
    End If
    mFocusBeforeModal = vbNullString
    mModalShowing = Empty
End Sub

' The parts Confirm draws, bottom to top.
Private Function ModalPartIds() As Variant
    ModalPartIds = Array("mdl_ov", "mdl_card", "mdl_ok", "mdl_cancel")
End Function

' Whether an id names a part of Confirm's dialog. The palette's parts
' share the reserved "mdl_" prefix, but its field holds focus as any
' field does: a dialog closing never takes it, and it keeps its watch.
Private Function IsDialogPart(ByVal partId As String) As Boolean
    Dim modalId As Variant

    For Each modalId In ModalPartIds()
        If partId = modalId Then
            IsDialogPart = True
            Exit Function
        End If
    Next modalId
End Function

' A dialog or the palette closing gives focus back to the control that
' held it, when that control can still take it.
Private Sub ReturnFocusTo(ByVal targetComponentId As String)
    Dim returnTo As ReDimUI

    If LenB(targetComponentId) = 0 Then Exit Sub
    If TryGetComponent(targetComponentId, returnTo) Then
        If returnTo.IsFocusable Then returnTo.TakeFocus Me, False
    End If
End Sub

Private Sub HideIfExists(ByVal targetComponentId As String)
    Dim componentValue As ReDimUI

    If TryGetComponent(targetComponentId, componentValue) Then
        componentValue.Visible False
    End If
End Sub

Friend Sub RaiseModalZOrder()
    Dim modalId As Variant
    Dim componentValue As ReDimUI

    For Each modalId In ModalPartIds()
        If TryGetComponent(CStr(modalId), componentValue) Then
            On Error Resume Next
            mSheet.Shapes(componentValue.ShapeName).ZOrder msoBringToFront
            On Error GoTo 0
        End If
    Next modalId
End Sub

' The part of the app's sheet its window shows. True when the window was
' read; while the sheet is behind another, A1:P36 stands in for it.
Friend Function ResolveViewport( _
    ByRef viewLeft As Double, _
    ByRef viewTop As Double, _
    ByRef viewWidth As Double, _
    ByRef viewHeight As Double _
) As Boolean
    Dim shownRange As Range

    On Error Resume Next
    If ActiveWindow Is Nothing Then
    ElseIf mSheet Is ActiveWindow.ActiveSheet Then
        Set shownRange = ActiveWindow.VisibleRange
    End If
    On Error GoTo 0
    ResolveViewport = Not shownRange Is Nothing
    If shownRange Is Nothing Then Set shownRange = mSheet.Range("A1:P36")
    viewLeft = shownRange.Left
    viewTop = shownRange.Top
    viewWidth = shownRange.Width
    viewHeight = shownRange.Height
End Function

' Paints the sheet background and hides gridlines so shapes sit on a clean
' canvas. Gridlines are window state, so they change only while this sheet
' is active.
Public Function PrepareCanvas( _
    Optional ByVal hideGridlines As Boolean = True, _
    Optional ByVal paintBackground As Boolean = True _
) As ReDimUI
    RequireRole ROLE_APP, "PrepareCanvas"
    If paintBackground Then
        mSheet.Cells.Interior.Color = mTheme.CanvasColor
        mCanvasPainted = True
    End If
    If hideGridlines Then
        mCanvasPrepared = True
        ReassertCanvas
    End If
    Set PrepareCanvas = Me
End Function

' Whether the app's sheet held none of its shapes when it mounted.
Friend Property Get SurfaceFresh() As Boolean
    SurfaceFresh = mSurfaceFresh
End Property

' Whether PrepareCanvas painted the sheet's cells in the canvas color.
Friend Property Get CanvasPainted() As Boolean
    CanvasPainted = mCanvasPainted
End Property

' The tab whose panel a Tabs control shows: 0 while the control is
' hidden or has no tabs, so its panels hide with it; -1 when the app
' has no Tabs control by that id, which gates nothing.
Friend Function ShownTabOf(ByVal tabsId As String) As Long
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "ShownTabOf"
    ShownTabOf = -1
    If TryGetComponent(tabsId, componentValue) Then
        ShownTabOf = componentValue.PanelTab
    End If
End Function

' Re-applies the controls on a Tabs control's panels that the tab now
' shown hides or shows. One that hides while it has keyboard focus
' commits and lets focus go first.
' A Tabs control's tab inserted (a step of 1) or removed (-1) at a
' position: its panel members' tab numbers follow their tabs.
Friend Sub ShiftTabMembers(ByVal tabsId As String, ByVal atPosition As Long, ByVal stepSize As Long)
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "ShiftTabMembers"
    For Each componentValue In mComponents
        If StrComp(componentValue.TabOwnerId, tabsId, vbTextCompare) = 0 Then
            componentValue.ShiftTabNumber atPosition, stepSize
        End If
    Next componentValue
End Sub

Friend Sub ReapplyTabMembers(ByVal tabsId As String, ByVal panelNow As Long)
    Dim componentValue As ReDimUI
    Dim shutNow As Boolean

    RequireRole ROLE_APP, "ReapplyTabMembers"
    For Each componentValue In mComponents
        If StrComp(componentValue.TabOwnerId, tabsId, vbTextCompare) = 0 Then
            shutNow = componentValue.TabShutUnder(panelNow)
            If shutNow <> componentValue.TabShut Then
                If shutNow And ReDimUI.IsComponentFocused(mAppId, _
                    componentValue.ComponentId) Then
                    ReDimUI.EndKeyboardFocus
                End If
                componentValue.Apply mSheet, mTheme, Me
            End If
        End If
    Next componentValue
End Sub

' Turns on the command palette: paletteKey, Ctrl+Shift+P unless another
' OnKey code is given ("" for none), opens it while the app's sheet is
' in front, and so does OpenCommandPalette from code.
Public Function CommandPalette(Optional ByVal paletteKey As String = "^+p") As ReDimUI
    RequireRole ROLE_APP, "CommandPalette"
    mPaletteOn = True
    ' The key binds as a control's Shortcut does, while the app's sheet is
    ' in front, and is Excel's elsewhere; bound as a HotKey it took Excel's
    ' Ctrl+Shift+P from every workbook while the app was mounted.
    mPaletteKey = vbNullString
    If LenB(paletteKey) > 0 Then mPaletteKey = CanonicalShortcut(paletteKey)
    ReDimUI.RefreshAccessKeys LenB(mPaletteKey) > 0
    Set CommandPalette = Me
End Function

' Whether a shortcut code is this app's palette key.
Friend Function PaletteKeyIs(ByVal keyCode As String) As Boolean
    If Not mPaletteOn Or LenB(mPaletteKey) = 0 Then Exit Function
    PaletteKeyIs = (StrComp(mPaletteKey, keyCode, vbTextCompare) = 0)
End Function

Friend Property Get PaletteOn() As Boolean
    PaletteOn = mPaletteOn
End Property

' The command palette: a field at the top of the visible window over a
' list of what the app can do. It lists the app's AddCommand entries,
' then each shown, enabled button with a click handler, then each
' MenuButton command as "Menu: Command"; typing filters them, and a
' pick closes the palette and runs its entry.
Public Sub OpenCommandPalette()
    Dim viewLeft As Double
    Dim viewTop As Double
    Dim viewWidth As Double
    Dim viewHeight As Double
    Dim cardWidth As Double
    Dim cardLeft As Double
    Dim cardTop As Double
    Dim entryTexts As Collection
    Dim paletteField As ReDimUI

    RequireRole ROLE_APP, "OpenCommandPalette"
    ' A dialog waiting on an answer keeps the app's commands behind it,
    ' as it keeps their shortcuts.
    If ModalUp() Then Exit Sub
    ResolveViewport viewLeft, viewTop, viewWidth, viewHeight
    cardWidth = 440
    If cardWidth > viewWidth - 16 Then cardWidth = viewWidth - 16
    If cardWidth < 160 Then cardWidth = 160
    cardLeft = viewLeft + (viewWidth - cardWidth) / 2
    cardTop = viewTop + 24
    Set entryTexts = BuildPaletteEntries()
    ' Opened again while open, it keeps the control it gives focus back
    ' to, where it took its own field for that control.
    If Not PaletteOpen Then
        mFocusBeforePalette = vbNullString
        If ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId) Then
            mFocusBeforePalette = ReDimUI.FocusedComponentId
        End If
    End If
    BeginUpdate
    mDrawingChrome = True
    Card(PALETTE_CARD_ID).AtRect(cardLeft, cardTop, cardWidth, 48).Text(vbNullString).Visible True
    Set paletteField = ComboBox(PALETTE_FIELD_ID)
    mDrawingChrome = False
    paletteField.AtRect(cardLeft + 12, cardTop + 12, cardWidth - 24, 24) _
        .Placeholder(Phrase(UI_TYPE_COMMAND)).RestrictToItems.Visible True
    paletteField.ItemsFrom entryTexts
    paletteField.InputValue = vbNullString
    paletteField.OnChange "ReDimHost.RdxPalettePick"
    EndUpdate
    If Not mRendered Then Render
    On Error Resume Next
    mSheet.Shapes(Card(PALETTE_CARD_ID).ShapeName).ZOrder msoBringToFront
    mSheet.Shapes(paletteField.ShapeName).ZOrder msoBringToFront
    On Error GoTo 0
    paletteField.TakeFocus Me, True
End Sub

' What the palette lists, with what each entry runs: the app's commands,
' each shown and enabled button with a click handler, and each menu's
' commands. A text listed once keeps its first entry.
Private Function BuildPaletteEntries() As Collection
    Dim entryTexts As Collection
    Dim componentValue As ReDimUI
    Dim commandWords As Variant

    Set entryTexts = New Collection
    Set mPaletteActions = New Collection
    If Not mCommandOrder Is Nothing Then
        For Each commandWords In mCommandOrder
            AddPaletteEntry entryTexts, CStr(commandWords), "cmd" & vbTab & CStr(commandWords)
        Next commandWords
    End If
    For Each componentValue In mComponents
        componentValue.OfferPaletteEntries Me, entryTexts
    Next componentValue
    Set BuildPaletteEntries = entryTexts
End Function

Friend Sub AddPaletteEntry( _
    ByVal entryTexts As Collection, _
    ByVal entryText As String, _
    ByVal entryAction As String _
)
    Dim existing As Variant

    If LenB(entryText) = 0 Then Exit Sub
    If TryGetItem(mPaletteActions, LCase$(entryText), existing) Then Exit Sub
    mPaletteActions.Add entryAction, LCase$(entryText)
    entryTexts.Add entryText
End Sub

Friend Property Get PaletteOpen() As Boolean
    Dim paletteField As ReDimUI

    If TryGetComponent(PALETTE_FIELD_ID, paletteField) Then
        PaletteOpen = paletteField.IsVisible
    End If
End Property

' The palette's pick: the palette closes, the keys go back where they
' were, and the entry runs.
Friend Sub RunPaletteEntry()
    Dim paletteField As ReDimUI
    Dim found As Variant
    Dim entryParts() As String
    Dim targetValue As ReDimUI
    Dim pickedText As String

    If Not TryGetComponent(PALETTE_FIELD_ID, paletteField) Then Exit Sub
    pickedText = paletteField.InputValue
    If mPaletteActions Is Nothing Then Exit Sub
    If Not TryGetItem(mPaletteActions, LCase$(pickedText), found) Then Exit Sub
    ClosePalette True
    entryParts = Split(CStr(found), vbTab)
    Select Case entryParts(0)
        Case "cmd"
            mLastCommand = entryParts(1)
            If LenB(CommandProcOf(entryParts(1))) > 0 Then
                ReDimUI.RunHandlerAs Me, Nothing, CommandProcOf(entryParts(1))
            End If
        Case "btn"
            If TryGetComponent(entryParts(1), targetValue) Then
                ReDimUI.DispatchShape targetValue.ShapeName
            End If
        Case "menu"
            If TryGetComponent(entryParts(1), targetValue) Then
                targetValue.RunCommandNamed Me, entryParts(2)
            End If
    End Select
End Sub

' Hides the palette; with restoreFocus the control that had the keys
' when it opened takes them back.
Friend Sub ClosePalette(ByVal restoreFocus As Boolean)
    If ReDimUI.FocusedComponentId = PALETTE_FIELD_ID Then
        If ReDimUI.IsComponentFocused(mAppId, PALETTE_FIELD_ID) Then
            ReDimUI.ClearKeyboardFocus
        End If
    End If
    BeginUpdate
    HideIfExists PALETTE_FIELD_ID
    HideIfExists PALETTE_CARD_ID
    EndUpdate
    If restoreFocus Then ReturnFocusTo mFocusBeforePalette
    mFocusBeforePalette = vbNullString
End Sub

' A stack member changed: the stack lays out again when next asked.
Friend Sub NoteStackTouched(ByVal stackId As String)
    Dim stackValue As ReDimUI

    If TryGetComponent(stackId, stackValue) Then
        stackValue.MarkStackStale
    End If
End Sub

' Sends a stack and each stack it sits in to the back, nearest first, so
' the outermost ends behind them all. A stack made inside another went to
' the back alone, behind its parent, whose fill then covered it.
Friend Sub SendStacksBack(ByVal stackId As String)
    Dim stackValue As ReDimUI
    Dim stackShape As Shape
    Dim hops As Long

    RequireRole ROLE_APP, "SendStacksBack"
    Do While LenB(stackId) > 0 And hops < 50
        hops = hops + 1
        If Not TryGetComponent(stackId, stackValue) Then Exit Do
        Set stackShape = DrawnShape(mSheet, stackValue.ShapeName)
        If Not stackShape Is Nothing Then stackShape.ZOrder msoSendToBack
        stackId = stackValue.StackOwnerId
    Loop
End Sub

' Whether a stack hides its members: it exists and is hidden.
Friend Function StackHidden(ByVal stackId As String) As Boolean
    Dim stackValue As ReDimUI

    If TryGetComponent(stackId, stackValue) Then
        StackHidden = Not stackValue.IsVisible
    End If
End Function

Friend Sub QueueReflow(ByVal stackId As String)
    Dim existing As Variant

    If mPendingReflows Is Nothing Then Set mPendingReflows = New Collection
    If TryGetItem(mPendingReflows, stackId, existing) Then Exit Sub
    mPendingReflows.Add stackId, stackId
End Sub

' The stacks whose members' flow changed lay out again once the flush has
' drawn everything, each moving only the members whose place changed; a
' stack that grew queues the stack it sits in.
Friend Sub ProcessPendingReflows()
    Dim stackId As String
    Dim stackValue As ReDimUI
    Dim roundNo As Long

    If mPendingReflows Is Nothing Then Exit Sub
    Do While mPendingReflows.Count > 0 And roundNo < 100
        roundNo = roundNo + 1
        stackId = CStr(mPendingReflows.Item(1))
        mPendingReflows.Remove 1
        If TryGetComponent(stackId, stackValue) Then
            stackValue.ReflowMembers mSheet, mTheme, Me
        End If
    Loop
End Sub

' A reflow outside a flush, for a member removed from its stack.
Friend Sub ReflowStackNow(ByVal stackId As String)
    Dim stackValue As ReDimUI

    If TryGetComponent(stackId, stackValue) Then
        stackValue.LeaveStack vbNullString
        stackValue.ReflowMembers mSheet, mTheme, Me
    End If
    ' A stack inside another queued the outer one's reflow as it resized,
    ' which waited for an unrelated flush.
    ProcessPendingReflows
End Sub

' Components placed Below or RightOf one that moved or changed size follow
' it; each one's draw moves the ones placed against it in turn. A draw
' this starts queues its own dependents for the loop here, where drawing
' them inside it nested a draw per link: a chain of 200 fields ran out of
' stack space when the first grew.
Friend Sub ReapplyDependents(ByVal anchorId As String, Optional ByVal drawnOnly As Boolean)
    Dim componentValue As ReDimUI
    Dim noted As Variant
    Dim queued As Variant
    Dim dependentId As Variant

    RequireRole ROLE_APP, "ReapplyDependents"
    ' Only a control something was placed against has dependents: a
    ' first draw of any other looks no further.
    If mPlacedAgainst Is Nothing Then Exit Sub
    If Not TryGetItem(mPlacedAgainst, anchorId, noted) Then Exit Sub
    If mReapplyQueue Is Nothing Then Set mReapplyQueue = New Collection
    mReapplyQueue.Add Array(anchorId, drawnOnly)
    If mReapplying Then Exit Sub
    mReapplying = True
    On Error GoTo Unwind
    Do While mReapplyQueue.Count > 0
        queued = mReapplyQueue.Item(1)
        mReapplyQueue.Remove 1
        If TryGetItem(mPlacedAgainst, CStr(queued(0)), noted) Then
            For Each dependentId In noted
                ' One since placed elsewhere, or removed, stays put.
                If TryGetComponent(CStr(dependentId), componentValue) Then
                    If StrComp(componentValue.PlacedRelativeTo, queued(0), vbTextCompare) = 0 Then
                        If Not queued(1) Or componentValue.HasDrawn Then
                            componentValue.Apply mSheet, mTheme, Me
                        End If
                    End If
                End If
            Next dependentId
        End If
    Loop
    mReapplying = False
    Exit Sub

Unwind:
    Dim capturedNumber As Long
    Dim capturedSource As String
    Dim capturedDescription As String
    capturedNumber = Err.Number
    capturedSource = Err.Source
    capturedDescription = Err.Description
    mReapplying = False
    Set mReapplyQueue = Nothing
    Err.Raise capturedNumber, capturedSource, capturedDescription
End Sub

' The count of changes that can move a control: a change to any control,
' or a stack laying out again. A control resolved since the last stands
' where it resolved.
Friend Property Get GeometryPass() As Long
    GeometryPass = mGeometryPass
End Property

Friend Sub NextGeometryPass()
    If mGeometryPass = 2147483647 Then mGeometryPass = 0
    mGeometryPass = mGeometryPass + 1
End Sub

' Resolves a target placed Below or RightOf others with the chain behind
' it, from the far end, each link against one already resolved: the last
' of 300 chained fields resolved the others nested one inside the next,
' out of stack space, and each draw along the chain did it again. A
' circle stops at the component count, and its resolution raises.
Friend Sub ResolveChainTo(ByVal hostSheet As Worksheet, ByVal targetValue As ReDimUI)
    Dim chainLinks() As ReDimUI
    Dim linkCount As Long
    Dim linkValue As ReDimUI
    Dim linkId As String

    Set linkValue = targetValue
    Do
        linkCount = linkCount + 1
        If linkCount = 1 Then
            ReDim chainLinks(1 To 16)
        ElseIf linkCount > UBound(chainLinks) Then
            ReDim Preserve chainLinks(1 To 2 * UBound(chainLinks))
        End If
        Set chainLinks(linkCount) = linkValue
        linkId = linkValue.PlacedRelativeTo
        If LenB(linkId) = 0 Or linkCount > mComponents.Count Then Exit Do
        If Not TryGetComponent(linkId, linkValue) Then Exit Do
        If linkValue.ResolvedIn(mGeometryPass) Then Exit Do
    Loop
    For linkCount = linkCount To 1 Step -1
        chainLinks(linkCount).EnsureGeometryResolved hostSheet, Me
    Next linkCount
End Sub

' Notes a control placed against another, whose draws then move it.
Friend Sub NoteAnchor(ByVal anchorId As String, ByVal dependentId As String)
    Dim noted As Variant
    Dim dependentIds As Collection

    If LenB(anchorId) = 0 Then Exit Sub
    If mPlacedAgainst Is Nothing Then Set mPlacedAgainst = New Collection
    If TryGetItem(mPlacedAgainst, anchorId, noted) Then
        Set dependentIds = noted
    Else
        Set dependentIds = New Collection
        mPlacedAgainst.Add dependentIds, anchorId
    End If
    If TryGetItem(dependentIds, dependentId, noted) Then Exit Sub
    dependentIds.Add dependentId, dependentId
End Sub

Friend Sub HandleSheetChange(ByVal changed As Range)
    Dim componentValue As ReDimUI

    For Each componentValue In mComponents
        componentValue.SyncInputFromSheet Me, changed
    Next componentValue
End Sub

' The rectangle the app's durable components occupy. Toasts anchor here so
' they appear beside the UI, not at the window's far edge on wide monitors.
Friend Function ContentBounds( _
    ByRef extentLeft As Double, _
    ByRef extentTop As Double, _
    ByRef extentRight As Double _
) As Boolean
    Dim componentValue As ReDimUI

    For Each componentValue In mComponents
        If componentValue.CountsForBounds Then
            If Not ContentBounds Then
                extentLeft = componentValue.BoundsLeft
                extentTop = componentValue.BoundsTop
                extentRight = componentValue.BoundsRight
                ContentBounds = True
            Else
                If componentValue.BoundsLeft < extentLeft Then
                    extentLeft = componentValue.BoundsLeft
                End If
                If componentValue.BoundsTop < extentTop Then
                    extentTop = componentValue.BoundsTop
                End If
                If componentValue.BoundsRight > extentRight Then
                    extentRight = componentValue.BoundsRight
                End If
            End If
        End If
    Next componentValue
End Function

Friend Function GetOrCreateComponent( _
    ByVal targetComponentId As String, _
    ByVal kindCode As Long _
) As ReDimUI
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "Component"
    RequireIdentifier targetComponentId, True, "Component", "componentId"
    ' Ids starting "mdl_" name the parts of Confirm and the command
    ' palette; an app may style them once drawn, but not make its own.
    If Not mDrawingChrome And StrComp(Left$(targetComponentId, 4), "mdl_", vbTextCompare) = 0 Then
        If Not TryGetComponent(targetComponentId, componentValue) Then
            RaiseError ERROR_INVALID_ARGUMENT, "Component", _
                "Component ids starting with ""mdl_"" belong to ReDim's dialogs."
        End If
    End If
    If TryGetComponent(targetComponentId, componentValue) Then
        If componentValue.ComponentKind <> kindCode Then
            RaiseError ERROR_INVALID_OPERATION, "Component", _
                "Component '" & targetComponentId & "' already exists as kind " & _
                KindName(componentValue.ComponentKind) & ", not " & _
                KindName(kindCode) & "."
        End If
        Set GetOrCreateComponent = componentValue
        Exit Function
    End If
    Set componentValue = New ReDimUI
    componentValue.ConfigureComponent mAppId, targetComponentId, kindCode
    mComponents.Add componentValue, targetComponentId
    mComponentOrder.Add targetComponentId, targetComponentId
    mTickablesStale = True
    If kindCode = KIND_SELECT Or kindCode = KIND_COMBO Or kindCode = KIND_DATE Then
        mDropControls = True
    End If
    Set GetOrCreateComponent = componentValue
End Function

Friend Function TryGetComponent( _
    ByVal targetComponentId As String, _
    ByRef found As ReDimUI _
) As Boolean
    TryGetComponent = TryGetObject(mComponents, targetComponentId, found)
End Function

Friend Function PeekComponent(ByVal targetComponentId As String) As ReDimUI
    Set PeekComponent = FindKeyed(mComponents, targetComponentId)
End Function

Public Property Get Component(ByVal targetComponentId As String) As ReDimUI
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "Component"
    If Not TryGetComponent(targetComponentId, componentValue) Then
        RaiseError ERROR_NOT_FOUND, "Component", _
            "No component is named '" & targetComponentId & "'."
    End If
    Set Component = componentValue
End Property

Public Property Get ComponentCount() As Long
    RequireRole ROLE_APP, "ComponentCount"
    ComponentCount = mComponents.Count
End Property

' ---------------------------------------------------------------
' State store
' ---------------------------------------------------------------

Public Sub SetState(ByVal stateKey As String, ByVal stateValue As Variant)
    RequireRole ROLE_APP, "SetState"
    StoreState stateKey, stateValue, Nothing
End Sub

' A control's own write to the key it writes. The controls bound to the
' key redraw, but the writer, which already shows the value, is not
' asked to take it back; a listener that then writes the key again
' reaches the writer like any other write.
Friend Sub WriteStateFrom( _
    ByVal writer As ReDimUI, _
    ByVal stateKey As String, _
    ByVal stateValue As Variant _
)
    RequireRole ROLE_APP, "WriteStateFrom"
    StoreState stateKey, stateValue, writer
End Sub

' Stores the value, redraws the controls bound to the key, then runs the
' key's listeners, so a listener reading a control sees the value it now
' shows. A draw that raises still lets the listeners run, then raises. A
' write that leaves the value as it was still redraws, so it overrules a
' setter, but runs no listener: a listener that writes back the value it
' read, as one that normalizes the key does, ran itself until VBA ran
' out of stack.
Private Sub StoreState( _
    ByVal stateKey As String, _
    ByVal stateValue As Variant, _
    ByVal writer As ReDimUI _
)
    Dim known As Variant
    Dim unchanged As Boolean
    Dim drawError As Long
    Dim drawSource As String
    Dim drawDescription As String

    If TryGetItem(mStateValues, stateKey, known) Then
        unchanged = SameStateValue(known, stateValue)
    Else
        mStateKeys.Add stateKey
    End If
    ReplaceItem mStateValues, stateKey, stateValue
    MarkBoundComponentsDirty stateKey, writer
    If mBatchDepth = 0 And mRendered Then
        On Error Resume Next
        FlushDirty
        drawError = Err.Number
        drawSource = Err.Source
        drawDescription = Err.Description
        On Error GoTo 0
    End If
    If Not unchanged Then InvokeStateHandlers stateKey
    If drawError <> 0 Then Err.Raise drawError, drawSource, drawDescription
End Sub

' Whether a write leaves a key's value as it was: the same type and the
' same value, Empty and Null alike. An object, an array, or an error
' value always counts as new.
Private Function SameStateValue(ByRef priorValue As Variant, ByRef writtenValue As Variant) As Boolean
    If IsObject(priorValue) Or IsObject(writtenValue) Then Exit Function
    If IsArrayValue(priorValue) Or IsArrayValue(writtenValue) Then Exit Function
    If VarType(priorValue) <> VarType(writtenValue) Then Exit Function
    Select Case VarType(writtenValue)
        Case vbEmpty, vbNull
            SameStateValue = True
        Case vbError
        Case Else
            SameStateValue = (priorValue = writtenValue)
    End Select
End Function

' A control seeding the key it writes: stored when the key has none,
' running no listener, since it happens while the app draws. Controls
' bound to the key redraw with it; Render seeds every key before it
' draws, so one drawn earlier in the build does not miss the value.
Friend Sub SeedState( _
    ByVal stateKey As String, _
    ByVal stateValue As Variant, _
    ByVal seeder As ReDimUI _
)
    Dim known As Variant

    RequireRole ROLE_APP, "SeedState"
    If TryGetItem(mStateValues, stateKey, known) Then Exit Sub
    mStateKeys.Add stateKey
    ReplaceItem mStateValues, stateKey, stateValue
    MarkBoundComponentsDirty stateKey, seeder
End Sub

' Sets the key only when it has no value yet, so setup code stays
' idempotent: re-running a build never clobbers values already in play.
Public Sub SetStateDefault(ByVal stateKey As String, ByVal stateValue As Variant)
    RequireRole ROLE_APP, "SetStateDefault"
    If HasState(stateKey) Then Exit Sub
    SetState stateKey, stateValue
End Sub

Public Property Get State(ByVal stateKey As String) As Variant
    Dim stored As Variant

    RequireRole ROLE_APP, "State"
    If Not TryGetItem(mStateValues, stateKey, stored) Then
        RaiseError ERROR_NOT_FOUND, "State", _
            "No state value is named '" & stateKey & "'. Set it with SetState first."
    End If
    AssignVariant State, stored
End Property

Public Property Get StateOrDefault( _
    ByVal stateKey As String, _
    ByVal fallback As Variant _
) As Variant
    Dim stored As Variant

    RequireRole ROLE_APP, "StateOrDefault"
    If TryGetItem(mStateValues, stateKey, stored) Then
        AssignVariant StateOrDefault, stored
    Else
        AssignVariant StateOrDefault, fallback
    End If
End Property

Public Property Get HasState(ByVal stateKey As String) As Boolean
    Dim stored As Variant

    RequireRole ROLE_APP, "HasState"
    HasState = TryGetItem(mStateValues, stateKey, stored)
End Property

' Every state key in the order it was first set, as an array from 0;
' an empty store gives an empty array. With State, enough to save the
' whole store wherever the host keeps it.
Public Property Get StateKeys() As Variant
    Dim keyList() As String
    Dim keyAt As Long

    RequireRole ROLE_APP, "StateKeys"
    If mStateKeys.Count = 0 Then
        StateKeys = Array()
        Exit Property
    End If
    ReDim keyList(0 To mStateKeys.Count - 1)
    For keyAt = 1 To mStateKeys.Count
        keyList(keyAt - 1) = mStateKeys.Item(keyAt)
    Next keyAt
    StateKeys = keyList
End Property

' The state store is deliberately in-memory only. Durability is the host
' application's concern: walk the store with StateKeys and State and save
' wherever fits (a hidden sheet, workbook names, a file), then reseed on
' build with SetStateDefault. ROneCOne.Json serializes and parses if JSON
' is the format of choice.

' Registers a zero-argument workbook procedure invoked after the key changes.
' Listens on a key, or on each key of an array: Array("volume", "mode").
' A listener already on a key is not added again, so a build that runs
' twice in a session still fires it once per change.
Public Sub OnStateChanged(ByVal watchedKeys As Variant, ByVal handlerProc As String)
    Dim handlers As Collection
    Dim stateKey As Variant
    Dim listed As Variant
    Dim alreadyListed As Boolean

    RequireRole ROLE_APP, "OnStateChanged"
    If Not IsArrayValue(watchedKeys) Then watchedKeys = Array(watchedKeys)
    For Each stateKey In watchedKeys
        Set handlers = FindHandlers(CStr(stateKey))
        If handlers Is Nothing Then
            Set handlers = New Collection
            mStateHandlers.Add handlers, CStr(stateKey)
        End If
        alreadyListed = False
        For Each listed In handlers
            If StrComp(CStr(listed), handlerProc, vbTextCompare) = 0 Then
                alreadyListed = True
                Exit For
            End If
        Next listed
        If Not alreadyListed Then handlers.Add handlerProc
    Next stateKey
End Sub

' Runs the key's listeners in the order they were added. One ReDim cannot
' run goes to the app's OnError sink, named with the key, as a click
' handler does, and the key's other listeners still run.
Private Sub InvokeStateHandlers(ByVal stateKey As String)
    Dim handlers As Collection
    Dim handlerProc As Variant
    Dim failure As String

    Set handlers = FindHandlers(stateKey)
    If handlers Is Nothing Then Exit Sub
    For Each handlerProc In handlers
        failure = vbNullString
        RdxHoldPump
        On Error Resume Next
        Application.Run CStr(handlerProc)
        If Err.Number <> 0 Then
            failure = HandlerFailureText(Nothing, CStr(handlerProc), Err.Number, _
                Err.Description, "state key '" & stateKey & "'")
        End If
        On Error GoTo 0
        RdxReleasePump
        If LenB(failure) > 0 Then ReportAppError failure
    Next handlerProc
End Sub

' TryGetObject is typed for ReDimUI values; handler lists are Collections
' and need their own lookup or the ByRef assignment fails at run time and
' reads as "not found".
Private Function FindHandlers(ByVal stateKey As String) As Collection
    On Error Resume Next
    Set FindHandlers = mStateHandlers.Item(stateKey)
    On Error GoTo 0
End Function

' The controls bound to the key redraw; each that follows it takes the
' value, except the writer, which shows it already.
Private Sub MarkBoundComponentsDirty(ByVal stateKey As String, ByVal writer As ReDimUI)
    Dim componentValue As ReDimUI

    For Each componentValue In mComponents
        If componentValue.IsBoundTo(stateKey) Then
            If Not componentValue Is writer Then componentValue.NoteStateWritten stateKey
            NotifyDirty componentValue.ComponentId
        End If
    Next componentValue
End Sub

' ---------------------------------------------------------------
' Rendering
' ---------------------------------------------------------------

Public Sub BeginUpdate()
    RequireRole ROLE_APP, "BeginUpdate"
    mBatchDepth = mBatchDepth + 1
End Sub

Public Sub EndUpdate()
    RequireRole ROLE_APP, "EndUpdate"
    If mBatchDepth > 0 Then mBatchDepth = mBatchDepth - 1
    If mBatchDepth = 0 And mRendered Then FlushDirty
End Sub

Public Sub Render()
    Dim orderedId As Variant
    Dim componentValue As ReDimUI
    Dim adoptedSheet As Boolean

    RequireRole ROLE_APP, "Render"
    For Each orderedId In mComponentOrder
        NotifyDirty CStr(orderedId)
    Next orderedId
    ' An explicit render rewrites the single-shape composites' parts (tick
    ' box, knob, radio rows, stepper, slider, drop-list caret), so a part
    ' moved or deleted by hand comes back. List composites keep the row
    ' state they diff against, as their whole-list signatures did before.
    For Each componentValue In mComponents
        componentValue.ForgetExtrasSignature
    Next componentValue
    ' Keys the controls write start at the values they show, before any
    ' control bound to one draws.
    For Each componentValue In mComponents
        componentValue.SeedWritesTo Me
    Next componentValue
    ' The first render on a sheet an earlier session drew sweeps what that
    ' session left: the parts only a focus, an open list, or a tooltip
    ' has, before anything draws, and a list's rows past what it now draws,
    ' after.
    adoptedSheet = (Not mRendered And Not mSurfaceFresh)
    If adoptedSheet Then SweepTransientParts
    mRendered = True
    mDrawnThemeRevision = mTheme.ThemeRevision
    FlushDirty
    PruneOrphanShapes adoptedSheet
    ' Anything rendered that needs frames (a slider's press watch, a
    ' spinner, a toast) arms the pump right here; demand alone only keeps
    ' an already-armed pump alive.
    If HasAppWork() Then ReDimUI.RequestPump
    ReDimUI.RefreshAccessKeys
End Sub

' Shapes with this app's prefix but no registered component are leftovers
' from renamed or removed components in an earlier build. Render sweeps them
' so iterating on app code never litters the sheet. With adoptedRows, the
' first render on a sheet an earlier session drew, a list's rows past the
' rows it draws now go too: a radio group saved with six items and opened
' with four kept two dead rows.
Private Sub PruneOrphanShapes(Optional ByVal adoptedRows As Boolean)
    Dim candidateShape As Shape
    Dim orphanNames As Collection
    Dim orphanName As Variant
    Dim namePrefix As String
    Dim remainder As String
    Dim orphanComponentId As String
    Dim partAt As Long
    Dim componentValue As ReDimUI
    Dim candidateName As String

    Set orphanNames = New Collection
    namePrefix = SHAPE_PREFIX & mAppId & "_"
    For Each candidateShape In mSheet.Shapes
        ' Names compare as ids do, without case: shapes saved as
        ' rdm_Orders_ belong to the app mounted as "orders".
        candidateName = candidateShape.Name
        If StrComp(Left$(candidateName, Len(namePrefix)), namePrefix, vbTextCompare) = 0 Then
            remainder = Mid$(candidateName, Len(namePrefix) + 1)
            partAt = InStr(1, remainder, PART_SEPARATOR)
            If partAt > 0 Then
                orphanComponentId = Left$(remainder, partAt - 1)
            Else
                orphanComponentId = remainder
            End If
            If Not TryGetComponent(orphanComponentId, componentValue) Then
                orphanNames.Add candidateName
            ElseIf adoptedRows And partAt > 0 Then
                If componentValue.RowPartStale(Mid$(remainder, partAt + Len(PART_SEPARATOR))) Then
                    orphanNames.Add candidateName
                End If
            End If
        End If
    Next candidateShape
    On Error Resume Next
    For Each orphanName In orphanNames
        mSheet.Shapes(CStr(orphanName)).Delete
    Next orphanName
    On Error GoTo 0
End Sub

' Before the first draw on a sheet an earlier session drew: the focus
' ring, key cursor, tooltip, and open list rows no control has yet in this
' session go, which stayed, dead and deaf, when the workbook was saved or
' the project reset while one showed.
Private Sub SweepTransientParts()
    Dim candidateShape As Shape
    Dim doomedNames As Collection
    Dim doomedName As Variant
    Dim namePrefix As String
    Dim candidateName As String
    Dim partAt As Long

    Set doomedNames = New Collection
    namePrefix = SHAPE_PREFIX & mAppId & "_"
    For Each candidateShape In mSheet.Shapes
        candidateName = candidateShape.Name
        If StrComp(Left$(candidateName, Len(namePrefix)), namePrefix, vbTextCompare) = 0 Then
            partAt = InStr(Len(namePrefix) + 1, candidateName, PART_SEPARATOR)
            If partAt > 0 Then
                If TransientPart(LCase$(Mid$(candidateName, partAt + Len(PART_SEPARATOR)))) Then
                    doomedNames.Add candidateName
                End If
            End If
        End If
    Next candidateShape
    On Error Resume Next
    For Each doomedName In doomedNames
        mSheet.Shapes(CStr(doomedName)).Delete
    Next doomedName
    On Error GoTo 0
End Sub

' A part only a focused control, an open drop list, or a showing tooltip
' has: the focus ring, a list's key cursor, the tip, and a drop list's
' rows, pagers, and empty row.
Private Function TransientPart(ByVal partName As String) As Boolean
    Select Case partName
        Case "fr", "kr", "tt", "optu", "optd", "optn"
            TransientPart = True
        Case Else
            If Left$(partName, 3) = "opt" And Len(partName) > 3 Then
                TransientPart = (Mid$(partName, 4) Like String$(Len(partName) - 3, "#"))
            End If
    End Select
End Function

Friend Sub NotifyDirty(ByVal targetComponentId As String)
    Dim existing As Variant

    NextGeometryPass
    If TryGetItem(mDirtyIds, targetComponentId, existing) Then Exit Sub
    mDirtyIds.Add targetComponentId, targetComponentId
End Sub

Friend Sub NotifyComponentTouched(ByVal targetComponentId As String)
    NotifyDirty targetComponentId
    If mBatchDepth = 0 And mRendered Then FlushDirty
End Sub

Public Sub FlushDirty()
    Dim componentValue As ReDimUI
    Dim pendingIds As Collection
    Dim drawIndex As Long
    Dim drawPass As Long
    Dim priorScreenUpdating As Boolean
    Dim toggledScreen As Boolean
    Dim shapesBefore As Long

    RequireRole ROLE_APP, "FlushDirty"
    If mDirtyIds.Count = 0 Then Exit Sub
    shapesBefore = mShapesMade
    priorScreenUpdating = Application.ScreenUpdating
    ' Several controls, or one list or calendar opening or closing (a dozen
    ' parts drawn or deleted at once), paint once at the end rather than
    ' part by part. A single control's usual repaint, such as a keystroke's,
    ' keeps the screen on, since the toggle redraws the scroll bars.
    If Not ReDimUI.InPumpTick Then
        If mDirtyIds.Count > 1 Then
            toggledScreen = True
        ElseIf mDropControls Then
            If TryGetComponent(CStr(mDirtyIds.Item(1)), componentValue) Then
                toggledScreen = componentValue.DrawsManyParts
            End If
        End If
        If toggledScreen Then Application.ScreenUpdating = False
    End If
    On Error GoTo RestoreScreen
    ' Each pass takes the dirty list and starts a fresh one, so a control
    ' a draw marks dirty (a seeded key's other controls) draws in the next
    ' pass, and a control whose draw raises leaves the list rather than
    ' failing every later flush.
    Do While mDirtyIds.Count > 0 And drawPass < 4
        drawPass = drawPass + 1
        Set pendingIds = mDirtyIds
        Set mDirtyIds = New Collection
        For drawIndex = 1 To pendingIds.Count
            If TryGetComponent(CStr(pendingIds.Item(drawIndex)), componentValue) Then
                componentValue.Apply mSheet, mTheme, Me
            End If
        Next drawIndex
    Loop
    Set pendingIds = Nothing
    ' A shape made while a dialog waits, as a toast an op's outcome shows,
    ' lands on top of everything; the dialog goes back above it, where the
    ' toast covered the dialog and a click on it took the dialog's keys.
    If mShapesMade <> shapesBefore And Not mDrawingChrome Then
        If ModalUp() Then RaiseModalZOrder
    End If
    ReleaseLostFocus
    ProcessPendingReflows
    If mToastRestackPending Then
        mToastRestackPending = False
        CompactToastSlots
    End If
    If toggledScreen Then Application.ScreenUpdating = priorScreenUpdating
    Exit Sub

RestoreScreen:
    Dim capturedNumber As Long
    Dim capturedSource As String
    Dim capturedDescription As String
    capturedNumber = Err.Number
    capturedSource = Err.Source
    capturedDescription = Err.Description
    ' The controls after the one that raised still wait to draw.
    If Not pendingIds Is Nothing Then
        For drawIndex = drawIndex + 1 To pendingIds.Count
            NotifyDirty CStr(pendingIds.Item(drawIndex))
        Next drawIndex
    End If
    If toggledScreen Then Application.ScreenUpdating = priorScreenUpdating
    Err.Raise capturedNumber, capturedSource, capturedDescription
End Sub

' The focused control the draw just hid or disabled lets focus go as a
' click elsewhere would: a field commits its edits, running OnChange,
' WritesTo, and its checks, where dropping the focus lost what was typed.
' It runs after the draw, not inside it, so the commit's own redraw never
' re-enters the control being drawn.
Private Sub ReleaseLostFocus()
    Dim focusedValue As ReDimUI

    If Not ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId) Then Exit Sub
    Set focusedValue = PeekComponent(ReDimUI.FocusedComponentId)
    If focusedValue Is Nothing Then Exit Sub
    If focusedValue.IsFocusable Then Exit Sub
    focusedValue.LeaveFocus Me, True
End Sub

Public Function SetTheme(ByVal themeValue As ReDimUI) As ReDimUI
    RequireRole ROLE_APP, "SetTheme"
    If themeValue Is Nothing Then
        RaiseError ERROR_INVALID_ARGUMENT, "SetTheme", "SetTheme requires a theme."
    End If
    Set mTheme = themeValue
    ' A theme in the look already drawn changes nothing on the sheet: a
    ' rebuild that set a fresh ReDimUI.ThemeLight restyled every control.
    If mRendered And themeValue.ThemeRevision = mDrawnThemeRevision Then
        Set SetTheme = Me
        Exit Function
    End If
    ' A painted canvas belongs to the theme too: without this, a theme
    ' swap left dark controls floating on the old light background.
    If mCanvasPainted Then
        On Error Resume Next
        mSheet.Cells.Interior.Color = mTheme.CanvasColor
        On Error GoTo 0
    End If
    ' Before the first Render the theme is only recorded. Rendering then
    ' swept the sheet's saved shapes before any control claimed them,
    ' drew each later builder call as it ran, and seeded WritesTo keys
    ' from values the build had yet to set.
    If mRendered Then Render
    Set SetTheme = Me
End Function

Public Property Get Theme() As ReDimUI
    RequireRole ROLE_APP, "Theme"
    Set Theme = mTheme
End Property

' Hover and press looks for the app's controls, and an open list whose
' highlight follows the pointer. Off by default: while on, the pump reads
' the pointer every frame the app's sheet is in front.
Public Function PointerEffects(Optional ByVal effectsOn As Boolean = True) As ReDimUI
    RequireRole ROLE_APP, "PointerEffects"
    mPointerEffects = effectsOn
    If Not effectsOn Then ClearPointerTarget
    If mRendered And HasAppWork() Then ReDimUI.RequestPump
    Set PointerEffects = Me
End Function

' Follows the Windows look: the app takes ThemeSystem now, and again
' when Windows switches between light and dark mode or changes its
' accent, which the app notices as its sheets activate, the selection
' moves, or the pump runs, at most every two seconds.
Public Function FollowSystemTheme(Optional ByVal followOn As Boolean = True) As ReDimUI
    RequireRole ROLE_APP, "FollowSystemTheme"
    mFollowSystem = followOn
    mAppliedSystemLook = vbNullString
    If followOn Then ReDimUI.CheckSystemLook True
    Set FollowSystemTheme = Me
End Function

Friend Property Get FollowsSystemTheme() As Boolean
    FollowsSystemTheme = mFollowSystem
End Property

' Rings a focused control that is not a text field in the accent. Off by
' default, where focus still moves and takes keys but draws nothing; a
' text field shows focus on its own border either way. A focused control
' redraws at once.
Public Function FocusRings(Optional ByVal ringsOn As Boolean = True) As ReDimUI
    RequireRole ROLE_APP, "FocusRings"
    If mFocusRings <> ringsOn Then
        mFocusRings = ringsOn
        If ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId) Then
            NotifyComponentTouched ReDimUI.FocusedComponentId
        End If
    End If
    Set FocusRings = Me
End Function

Friend Property Get ShowsFocusRings() As Boolean
    ShowsFocusRings = mFocusRings
End Property

' Takes the Windows look when it differs from the one the app last took;
' SetTheme only records it before the first Render.
Friend Sub MatchSystemLook(ByVal lookKey As String)
    If lookKey = mAppliedSystemLook Then Exit Sub
    mAppliedSystemLook = lookKey
    SetTheme ReDimUI.ThemeSystem
End Sub

' Registers this app as a window: its sheet participates in Navigate and
' NavigateBack, shown alone among registered windows like a form.
Public Function AsWindow() As ReDimUI
    RequireRole ROLE_APP, "AsWindow"
    mIsWindow = True
    ReDimUI.RegisterWindow mAppId
    Set AsWindow = Me
End Function

Public Property Get IsWindow() As Boolean
    RequireRole ROLE_APP, "IsWindow"
    IsWindow = mIsWindow
End Property

' Display name for navigation chrome; the app id is the fallback.
Public Function WindowTitle(ByVal titleText As String) As ReDimUI
    RequireRole ROLE_APP, "WindowTitle"
    mWindowTitle = titleText
    Set WindowTitle = Me
End Function

Friend Property Get WindowTitleOrId() As String
    If LenB(mWindowTitle) > 0 Then
        WindowTitleOrId = mWindowTitle
    Else
        WindowTitleOrId = mAppId
    End If
End Property

' Renders one tab per registered window across the top of this app's
' sheet, active tab highlighted. Bars refresh on every Navigate, so late
' registrations and removed windows are picked up automatically.
Public Function NavBar( _
    Optional ByVal leftPoints As Double = 24, _
    Optional ByVal topPoints As Double = 8, _
    Optional ByVal tabWidth As Double = 110, _
    Optional ByVal tabHeight As Double = 26 _
) As ReDimUI
    RequireRole ROLE_APP, "NavBar"
    mHasNavBar = True
    mNavBarLeft = leftPoints
    mNavBarTop = topPoints
    mNavBarTabWidth = tabWidth
    mNavBarTabHeight = tabHeight
    RefreshNavBar
    Set NavBar = Me
End Function

Friend Sub RefreshNavBar()
    Dim registeredIds As Collection
    Dim windowId As Variant
    Dim componentValue As ReDimUI
    Dim staleIds As Collection
    Dim staleId As Variant
    Dim known As Boolean
    Dim idx As Long
    Dim tabButton As ReDimUI

    If Not mHasNavBar Then Exit Sub
    Set registeredIds = ReDimUI.WindowIds
    BeginUpdate
    ' Tabs for windows that no longer exist get removed before rebuilding.
    Set staleIds = New Collection
    For Each componentValue In mComponents
        If Left$(componentValue.ComponentId, 4) = "nvb_" Then
            known = False
            For Each windowId In registeredIds
                If "nvb_" & CStr(windowId) = componentValue.ComponentId Then
                    known = True
                    Exit For
                End If
            Next windowId
            If Not known Then staleIds.Add componentValue.ComponentId
        End If
    Next componentValue
    For Each staleId In staleIds
        Component(CStr(staleId)).Remove
    Next staleId
    For Each windowId In registeredIds
        idx = idx + 1
        Set tabButton = Button("nvb_" & CStr(windowId))
        tabButton.AtRect mNavBarLeft + (idx - 1) * (mNavBarTabWidth + 6), _
            mNavBarTop, mNavBarTabWidth, mNavBarTabHeight
        tabButton.Text ReDimUI.App(CStr(windowId)).WindowTitleOrId
        tabButton.NavigatesTo CStr(windowId)
        If ReDimUI.ActiveWindowId = CStr(windowId) Then
            tabButton.Primary
        Else
            tabButton.Secondary
        End If
    Next windowId
    EndUpdate
End Sub

' Zero-argument workbook procedures run after this window is shown or
' hidden by navigation, in the spirit of form Load and Deactivate.
Public Function OnShow(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_APP, "OnShow"
    mOnShowProc = handlerProc
    Set OnShow = Me
End Function

Public Function OnHide(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_APP, "OnHide"
    mOnHideProc = handlerProc
    Set OnHide = Me
End Function

' OnShow and OnHide run with the app as ReDimUI.SenderApp, and a failure
' goes to its error sink, where it was dropped without a trace.
Friend Sub InvokeShow()
    If LenB(mOnShowProc) > 0 Then ReDimUI.RunHandlerAs Me, Nothing, mOnShowProc
End Sub

Friend Sub InvokeHide()
    If LenB(mOnHideProc) > 0 Then ReDimUI.RunHandlerAs Me, Nothing, mOnHideProc
End Sub

' Gridlines are window state, not sheet state, so a freshly activated
' window re-hides them if its canvas was prepared.
Friend Sub ReassertCanvas()
    If Not mCanvasPrepared Then Exit Sub
    On Error Resume Next
    If mSheet Is ActiveWindow.ActiveSheet Then
        ActiveWindow.DisplayGridlines = False
    End If
    On Error GoTo 0
End Sub

' Treats the app sheet as an application surface: users cannot enter cell
' edit mode or drag shapes there, which also keeps the pump from stalling
' in edit mode, while UserInterfaceOnly leaves every framework write free.
' Locked canvas cells are also unselectable by default - no selection
' rectangle on the app surface - while deliberately unlocked cells
' (cell-backed TextInput) stay selectable and editable; pass
' allowCellSelection:=True to keep the grid selectable. With no control
' focused and a locked cell active, the surface holds the keys that type
' into a cell, since Excel answers any of them there with its
' protected-cell notice, whatever the selection rule. Opt-in, and scoped
' to this one sheet. Call after Render.
Public Function ProtectSurface( _
    Optional ByVal protectOn As Boolean = True, _
    Optional ByVal allowCellSelection As Boolean = False _
) As ReDimUI
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "ProtectSurface"
    If protectOn Then
        For Each componentValue In mComponents
            componentValue.UnlockInputCell mSheet
        Next componentValue
        RestoreSurfaceProtection
        If allowCellSelection Then
            ApplySelectionRule xlNoRestrictions
        Else
            ApplySelectionRule xlUnlockedCells
        End If
        mSurfaceProtected = True
    Else
        On Error Resume Next
        mSheet.Unprotect
        ApplySelectionRule xlNoRestrictions
        On Error GoTo 0
        mSurfaceProtected = False
    End If
    ReDimUI.SyncSurfaceKeys
    Set ProtectSurface = Me
End Function

' Sets the sheet's selection rule, or keeps it for later while no window is
' active: EnableSelection set then fails past any error trap, and under
' test it took Excel down. A workbook's open event that runs after Enable
' Editing in Protected View, before its window shows, is such a moment.
' The rule waits for the next sheet or workbook to come forward.
Private Sub ApplySelectionRule(ByVal selectionRule As XlEnableSelection)
    mSelectionRule = selectionRule
    mSelectionRulePending = (ActiveWindow Is Nothing)
    If Not mSelectionRulePending Then mSheet.EnableSelection = selectionRule
End Sub

' A selection rule that waited for a window, set now that one is active.
Friend Sub ApplyPendingSelectionRule()
    If Not mSelectionRulePending Then Exit Sub
    If ActiveWindow Is Nothing Then Exit Sub
    mSelectionRulePending = False
    On Error Resume Next
    mSheet.EnableSelection = mSelectionRule
    On Error GoTo 0
End Sub

Public Property Get IsSurfaceProtected() As Boolean
    RequireRole ROLE_APP, "IsSurfaceProtected"
    IsSurfaceProtected = mSurfaceProtected
End Property

' Drawing-object protection refuses Shape.Duplicate even under
' UserInterfaceOnly. A surface ReDim protected lifts for a copy's moment,
' about a tenth of a millisecond with the protection put back as
' ProtectSurface set it (the selection rule survives). True when lifted.
Friend Function LiftSurfaceProtection() As Boolean
    If Not mSurfaceProtected Then Exit Function
    On Error Resume Next
    mSheet.Unprotect
    LiftSurfaceProtection = (Err.Number = 0)
    On Error GoTo 0
End Function

Friend Sub RestoreSurfaceProtection()
    mSheet.Protect DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True
End Sub

' Application.OnKey with lifecycle management: registered keys are released
' on Unmount and Shutdown so no binding outlives its app.
Public Sub HotKey(ByVal keyCode As String, ByVal handlerProc As String)
    RequireRole ROLE_APP, "HotKey"
    Application.OnKey keyCode, handlerProc
    If mHotKeys Is Nothing Then Set mHotKeys = New Collection
    mHotKeys.Add Array(keyCode, handlerProc)
End Sub

Public Sub ClearHotKeys()
    Dim hotKeyEntry As Variant

    RequireRole ROLE_APP, "ClearHotKeys"
    HoldHotKeys True
    ' A key another app binds too, as two apps' HotKey calls on one key
    ' do, goes back to that app, where unmounting one left the key with
    ' Excel for both.
    If Not mHotKeys Is Nothing Then
        For Each hotKeyEntry In mHotKeys
            ReDimUI.RebindHotKeyElsewhere CStr(hotKeyEntry(0)), mAppId
        Next hotKeyEntry
    End If
    Set mHotKeys = New Collection
End Sub

Friend Sub RebindHotKeyElsewhere(ByVal keyCode As String, ByVal releasingAppId As String)
    Dim appValue As ReDimUI

    If Not IsFactory(Me) Then
        ReDimUI.RebindHotKeyElsewhere keyCode, releasingAppId
        Exit Sub
    End If
    For Each appValue In mApps
        If StrComp(appValue.AppId, releasingAppId, vbTextCompare) <> 0 Then
            appValue.RebindHotKey keyCode
        End If
    Next appValue
End Sub

' Binds the key again when this app holds it.
Friend Sub RebindHotKey(ByVal keyCode As String)
    Dim hotKeyEntry As Variant

    If mHotKeys Is Nothing Then Exit Sub
    For Each hotKeyEntry In mHotKeys
        If StrComp(CStr(hotKeyEntry(0)), keyCode, vbTextCompare) = 0 Then
            On Error Resume Next
            Application.OnKey keyCode, CStr(hotKeyEntry(1))
            On Error GoTo 0
            Exit Sub
        End If
    Next hotKeyEntry
End Sub

' The app's hot keys bound again, over whatever took their keys meanwhile.
Friend Sub RebindHotKeys()
    HoldHotKeys False
End Sub

' A workbook close lets the app's hot keys go before its code unloads,
' and puts away a tooltip, which would be saved with the sheet; a
' cancelled close binds the hot keys again.
Friend Sub HoldAppForClose(ByVal held As Boolean)
    HoldHotKeys held
    If held Then HideTooltip
End Sub

' Gives the app's hot keys back to Excel, or binds them again, keeping
' the list.
Private Sub HoldHotKeys(ByVal released As Boolean)
    Dim hotKeyEntry As Variant

    If mHotKeys Is Nothing Then Exit Sub
    On Error Resume Next
    For Each hotKeyEntry In mHotKeys
        If released Then
            Application.OnKey CStr(hotKeyEntry(0))
        Else
            Application.OnKey CStr(hotKeyEntry(0)), CStr(hotKeyEntry(1))
        End If
    Next hotKeyEntry
    On Error GoTo 0
End Sub

Friend Sub ReleaseAppResources()
    RequireRole ROLE_APP, "ReleaseAppResources"
    ClearHotKeys
    ' A tooltip showing now would stay on the sheet, and be saved with it,
    ' as would the hover look of the control under the pointer.
    HideTooltip
    ClearPointerTarget
End Sub

' Removes every component shape and unregisters the app.
Public Sub Unmount(Optional ByVal deleteShapes As Boolean = True)
    Dim workValue As ReDimUI

    RequireRole ROLE_APP, "Unmount"
    For Each workValue In mAsyncOps
        workValue.AbandonWork
    Next workValue
    For Each workValue In mJobs
        workValue.AbandonWork
    Next workValue
    ReleaseAppResources
    If ReDimUI.FocusedComponentId <> vbNullString Then
        If ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId) Then
            ReDimUI.ClearKeyboardFocus
        End If
    End If
    If mSurfaceProtected Then ProtectSurface False
    ' One pass over the sheet finds every shape carrying this app's
    ' prefix, parts and leftovers alike, and one call deletes them.
    If deleteShapes Then
        DeleteShapesNamed mSheet, SHAPE_PREFIX & mAppId & "_", vbNullString
    End If
    Set mComponents = New Collection
    Set mComponentOrder = New Collection
    Set mDirtyIds = New Collection
    Set mTickables = Nothing
    ReDimUI.ForgetApp mAppId
    ReDimUI.RefreshAccessKeys
    ' An app taken down on purpose stays down: a click on a shape it left
    ' builds nothing.
    If LenB(RecordedRebuild(mAppId)) > 0 Then RebuildsWith vbNullString
End Sub

Friend Sub ForgetApp(ByVal targetAppId As String)
    Dim existing As ReDimUI

    If Not IsFactory(Me) Then
        ReDimUI.ForgetApp targetAppId
        Exit Sub
    End If
    EnsureFactory
    If TryGetObject(mApps, targetAppId, existing) Then mApps.Remove targetAppId
    ForgetWindow targetAppId
End Sub

' A failure goes to the app's OnError procedure; without one it shows on
' the status bar, which the next status replaces, and in the Immediate
' window, where a developer finds it afterwards.
Friend Sub ReportAppError(ByVal messageText As String)
    RequireRole ROLE_APP, "ReportAppError"
    If LenB(mErrorHandlerProc) > 0 Then
        RdxHoldPump
        On Error Resume Next
        Application.Run mErrorHandlerProc, messageText
        On Error GoTo 0
        RdxReleasePump
    Else
        Application.StatusBar = messageText
        Debug.Print messageText
    End If
End Sub

' Registers a one-argument workbook procedure that receives handler failures.
Public Sub OnError(ByVal handlerProc As String)
    RequireRole ROLE_APP, "OnError"
    mErrorHandlerProc = handlerProc
End Sub

' A reset of the project, End in VBA's error dialog or an edit in the VBA
' editor, forgets every app, and its shapes stop answering clicks. With
' RebuildsWith, the first click on one of the app's shapes after that runs
' buildProc, which mounts and renders the app again, and then carries out
' the click. The name is kept in a hidden workbook name, which a reset
' leaves alone, and written only when it changes. "" forgets it, as
' Unmount does.
Public Function RebuildsWith(ByVal buildProc As String) As ReDimUI
    RequireRole ROLE_APP, "RebuildsWith"
    If buildProc <> RecordedRebuild(mAppId) Then
        On Error Resume Next
        ThisWorkbook.Names(REBUILD_NAME_PREFIX & mAppId).Delete
        On Error GoTo 0
        If LenB(buildProc) > 0 Then
            ThisWorkbook.Names.Add REBUILD_NAME_PREFIX & mAppId, _
                "=""" & Replace(buildProc, """", """""") & """", False
        End If
    End If
    Set RebuildsWith = Me
End Function

' One app tick, split into isolated sections so a fault in one duty can
' never silently skip the rest: the compaction bug hid for months
' inside exactly that kind of swallowed abort. Faults stay silent to
' the user but count on the factory, where tests can prove there were
' none.
Friend Sub TickApp( _
    ByVal nowMs As LongLong, _
    ByVal elapsedMs As Long, _
    ByVal runWork As Boolean _
)
    TickOpsSection runWork
    TickJobsSection nowMs, runWork
    TickComponentsSection nowMs, elapsedMs, runWork
End Sub

' Each op ticks on its own guard, so one that faults does not hold up
' the ops after it.
Private Sub TickOpsSection(ByVal runWork As Boolean)
    Dim opValue As ReDimUI

    If Not runWork Then Exit Sub
    For Each opValue In mAsyncOps
        If opValue.OpIsRunning Then
            On Error Resume Next
            Err.Clear
            opValue.TickOp Me
            If Err.Number <> 0 Then
                Err.Clear
                ReDimUI.NoteTickFault
            End If
            On Error GoTo 0
        End If
    Next opValue
End Sub

' Paced jobs self-gate on the wall clock, so sampling them every frame
' tightens their timing; budget jobs stay on the work cadence and give
' animations room while they run.
Private Sub TickJobsSection(ByVal nowMs As LongLong, ByVal runWork As Boolean)
    Dim jobValue As ReDimUI
    Dim componentValue As ReDimUI
    Dim animating As Boolean

    On Error GoTo Fault
    For Each componentValue In Tickables()
        If componentValue.NeedsAnimation Then
            animating = True
            Exit For
        End If
    Next componentValue
    For Each jobValue In mJobs
        If jobValue.JobIsRunning Then
            jobValue.TickJob Me, nowMs, runWork, animating
        End If
    Next jobValue
    Exit Sub
Fault:
    ReDimUI.NoteTickFault
End Sub

Private Sub TickComponentsSection( _
    ByVal nowMs As LongLong, _
    ByVal elapsedMs As Long, _
    ByVal runWork As Boolean _
)
    Dim componentValue As ReDimUI
    Dim expiredIds As Collection
    Dim expiredId As Variant
    Dim leftButtonDown As Boolean
    Dim anyButtonDown As Boolean
    Dim pressEdge As Boolean

    On Error GoTo Fault
    ' Sliders drag with the left button only; the field blur watch treats
    ' a press of either button as clicking away.
    ReDimUI.ReadButtons leftButtonDown, anyButtonDown
    pressEdge = (anyButtonDown And Not mFieldPrevButtonDown)
    mFieldPrevButtonDown = anyButtonDown
    If ReDimUI.ConsumeForcedPressEdge() Then pressEdge = True
    Set expiredIds = New Collection
    For Each componentValue In Tickables()
        TickOneComponent componentValue, nowMs, elapsedMs, runWork, leftButtonDown, _
            anyButtonDown, pressEdge, expiredIds
    Next componentValue
    ' Toasts done fading leave before the pointer and focus watches run, so
    ' a fault in those cannot hold them on the sheet.
    For Each expiredId In expiredIds
        If TryGetComponent(CStr(expiredId), componentValue) Then
            componentValue.Remove
        End If
    Next expiredId
    If expiredIds.Count > 0 Then CompactToastSlots
    TickPointer nowMs, leftButtonDown
    TickHold nowMs, leftButtonDown
    ' The control holding keyboard focus, tickable or not, watches for a
    ' press elsewhere or a moved selection.
    If ReDimUI.IsComponentFocused(mAppId, ReDimUI.FocusedComponentId) Then
        If TryGetComponent(ReDimUI.FocusedComponentId, componentValue) Then
            componentValue.TickFocusWatch Me, pressEdge, runWork, anyButtonDown
        End If
    End If
    Exit Sub
Fault:
    ReDimUI.NoteTickFault
End Sub

' One control's part of a frame, on a guard of its own. With one guard for
' the whole pass, a control that faulted every frame stopped every control
' after it: toasts stayed past their time, a dismissed toast never finished
' fading, and the tray never closed up.
Private Sub TickOneComponent( _
    ByVal componentValue As ReDimUI, _
    ByVal nowMs As LongLong, _
    ByVal elapsedMs As Long, _
    ByVal runWork As Boolean, _
    ByVal leftButtonDown As Boolean, _
    ByVal anyButtonDown As Boolean, _
    ByVal pressEdge As Boolean, _
    ByVal expiredIds As Collection _
)
    On Error GoTo Fault
    componentValue.TickAnimation mSheet, elapsedMs
    componentValue.TickPressDrag Me, leftButtonDown
    componentValue.TickListWatch pressEdge, runWork, anyButtonDown
    If runWork Then
        If componentValue.IsExpiredToast(nowMs) Then componentValue.BeginToastExit
    End If
    If componentValue.IsToastExitDone Then expiredIds.Add componentValue.ComponentId
    Exit Sub
Fault:
    ReDimUI.NoteTickFault
End Sub

' True while the app reads the pointer every frame: pointer effects on
' or a control with a tooltip, with its sheet in front.
Private Function NeedsPointerWatch() As Boolean
    If Not (mPointerEffects Or mHasTooltips) Then Exit Function
    NeedsPointerWatch = SheetInFront(Me)
End Function

' The control under the pointer takes the hover look, and the press look
' while the left button that went down on it stays down; an open list
' under a moving pointer moves its highlight to the row there.
Private Sub TickPointer(ByVal nowMs As LongLong, ByVal leftButtonDown As Boolean)
    Dim pointsX As Double
    Dim pointsY As Double
    Dim hitId As String
    Dim hitPart As String
    Dim pressedNow As Boolean
    Dim pointerMoved As Boolean
    Dim componentValue As ReDimUI

    If Not NeedsPointerWatch() Then
        If LenB(mHoverTargetId) > 0 Then ClearPointerTarget
        If LenB(mTipShownId) > 0 Then HideTooltip
        mTipTargetId = vbNullString
        Exit Sub
    End If
    If ReDimUI.FramePointer(pointsX, pointsY) Then
        HitTestPoint pointsX, pointsY, hitId, hitPart
        pointerMoved = (pointsX <> mHoverPointX Or pointsY <> mHoverPointY)
        mHoverPointX = pointsX
        mHoverPointY = pointsY
    End If
    If leftButtonDown And Not mHoverPrevDown Then
        mPressTargetId = hitId
        mPressTargetPart = hitPart
    ElseIf Not leftButtonDown Then
        mPressTargetId = vbNullString
        mPressTargetPart = vbNullString
    End If
    mHoverPrevDown = leftButtonDown
    pressedNow = leftButtonDown And LenB(hitId) > 0 _
        And hitId = mPressTargetId And hitPart = mPressTargetPart
    If hitId <> mHoverTargetId Or hitPart <> mHoverTargetPart Then
        ClearPointerTarget
        mHoverTargetId = hitId
        mHoverTargetPart = hitPart
        mHoverPressedShown = pressedNow
        If TryGetComponent(hitId, componentValue) Then
            componentValue.SetPointerLook True, hitPart, pressedNow
        End If
    ElseIf pressedNow <> mHoverPressedShown Then
        mHoverPressedShown = pressedNow
        If TryGetComponent(hitId, componentValue) Then
            componentValue.SetPointerLook True, hitPart, pressedNow
        End If
    End If
    If pointerMoved And LenB(hitId) > 0 Then
        If TryGetComponent(hitId, componentValue) Then
            componentValue.FollowListPointer hitPart
        End If
    End If
    TickTooltip nowMs, hitId, leftButtonDown, pointsX, pointsY
End Sub

' A tooltip shows once the pointer has rested on its control for the
' Windows tooltip delay, the double-click time; a move of more than a few
' points starts the wait over, so a pointer passing through raises none.
' It goes when the pointer leaves the control, a button goes down, the
' control opens its list, or the pointer reaches the tip itself, so a
' click there lands on what the tip covered. After any of those it stays
' away until the pointer leaves the control.
Private Sub TickTooltip( _
    ByVal nowMs As LongLong, _
    ByVal hitId As String, _
    ByVal leftButtonDown As Boolean, _
    ByVal pointsX As Double, _
    ByVal pointsY As Double _
)
    Dim componentValue As ReDimUI

    If hitId <> mTipTargetId Then
        HideTooltip
        mTipTargetId = hitId
        mTipSinceMs = nowMs
        mTipRestX = pointsX
        mTipRestY = pointsY
        mTipSuppressed = False
    End If
    If leftButtonDown Then
        HideTooltip
        mTipSuppressed = True
        Exit Sub
    End If
    If mTipSuppressed Or LenB(hitId) = 0 Then Exit Sub
    If LenB(mTipShownId) > 0 Then
        If pointsX >= mTipLeft - 2 And pointsX <= mTipRight + 2 _
            And pointsY >= mTipTop - 2 And pointsY <= mTipBottom + 2 Then
            HideTooltip
            mTipSuppressed = True
        ElseIf TryGetComponent(mTipShownId, componentValue) Then
            If componentValue.ListIsOpen Then
                HideTooltip
                mTipSuppressed = True
            ElseIf componentValue.TooltipWords <> mTipShownText Then
                ' Its words changed while it showed, as when the control is
                ' disabled under the pointer: it goes, and shows the new
                ' words on the next frame.
                HideTooltip
            End If
        End If
        Exit Sub
    End If
    If Abs(pointsX - mTipRestX) > TIP_REST_SLOP Or Abs(pointsY - mTipRestY) > TIP_REST_SLOP Then
        mTipRestX = pointsX
        mTipRestY = pointsY
        mTipSinceMs = nowMs
        Exit Sub
    End If
    If nowMs - mTipSinceMs < GetDoubleClickTime() Then Exit Sub
    If Not TryGetComponent(hitId, componentValue) Then Exit Sub
    If componentValue.DrawTooltip(pointsX, pointsY, mTipLeft, mTipTop, mTipRight, _
        mTipBottom) Then
        mTipShownId = hitId
        mTipShownText = componentValue.TooltipWords
    End If
End Sub

Private Sub HideTooltip()
    Dim componentValue As ReDimUI

    If LenB(mTipShownId) = 0 Then Exit Sub
    If TryGetComponent(mTipShownId, componentValue) Then
        componentValue.ClearTooltipPart
    End If
    mTipShownId = vbNullString
End Sub

' A click on a tooltip puts it away, as a press anywhere does.
Friend Sub DismissTooltip()
    HideTooltip
    mTipSuppressed = True
End Sub

' A control got a tooltip: the pointer watch starts, and a rendered app
' arms the pump for it.
Friend Sub NoteTooltips()
    mHasTooltips = True
    If mRendered And HasAppWork() Then ReDimUI.RequestPump
End Sub

' Hold-to-repeat: a press held on a stepper's minus or plus, a drop
' list's pager, a transfer panel's paging arrow, a table's footer pager,
' or an open calendar's month arrow repeats its action
' after the Windows keyboard repeat delay, at the keyboard repeat rate,
' while the pointer stays on the part. The release then fires OnChange
' once and swallows the click Excel delivers for it.
Private Sub TickHold(ByVal nowMs As LongLong, ByVal leftButtonDown As Boolean)
    Dim pointsX As Double
    Dim pointsY As Double
    Dim hitId As String
    Dim hitPart As String
    Dim componentValue As ReDimUI

    If leftButtonDown And Not mHoldPrevDown Then
        mHoldId = vbNullString
        If SheetInFront(Me) Then
            If ReDimUI.FramePointer(pointsX, pointsY) Then
                HitTestPoint pointsX, pointsY, hitId, hitPart
            End If
            If TryGetComponent(hitId, componentValue) Then
                If componentValue.RepeatsPart(hitPart) Then
                    mHoldId = hitId
                    mHoldPart = hitPart
                    mHoldNextMs = nowMs + HoldDelayMs()
                    mHoldRepeats = 0
                    componentValue.BeginHold
                End If
            End If
        End If
    ElseIf leftButtonDown And LenB(mHoldId) > 0 Then
        If nowMs >= mHoldNextMs Then
            If ReDimUI.FramePointer(pointsX, pointsY) Then
                HitTestPoint pointsX, pointsY, hitId, hitPart
            End If
            If hitId = mHoldId And hitPart = mHoldPart Then
                If TryGetComponent(mHoldId, componentValue) Then
                    ' A control disabled, hidden, or busy since the press,
                    ' by a handler or a listener, stops repeating.
                    If componentValue.RepeatsPart(mHoldPart) Then
                        componentValue.RepeatPart Me, mHoldPart
                        mHoldRepeats = mHoldRepeats + 1
                    End If
                End If
            End If
            mHoldNextMs = nowMs + HoldRepeatMs()
        End If
    ElseIf Not leftButtonDown And LenB(mHoldId) > 0 Then
        If TryGetComponent(mHoldId, componentValue) Then
            componentValue.EndHold Me, mHoldRepeats > 0
        End If
        mHoldId = vbNullString
    End If
    mHoldPrevDown = leftButtonDown
End Sub

' The Windows keyboard repeat delay, 250 to 1000 ms, and the interval
' of its repeat rate, from about 400 ms down to 33 ms.
Private Function HoldDelayMs() As Long
    Dim delayCode As Long

    delayCode = 1
    If SystemParametersInfo(SPI_GETKEYBOARDDELAY, 0, delayCode, 0) = 0 Then
        delayCode = 1
    End If
    If delayCode < 0 Or delayCode > 3 Then delayCode = 1
    HoldDelayMs = (delayCode + 1) * 250
End Function

Private Function HoldRepeatMs() As Long
    Dim speedCode As Long

    speedCode = 31
    If SystemParametersInfo(SPI_GETKEYBOARDSPEED, 0, speedCode, 0) = 0 Then
        speedCode = 31
    End If
    If speedCode < 0 Or speedCode > 31 Then speedCode = 31
    HoldRepeatMs = CLng(1000 / (2.5 + speedCode * 27.5 / 31))
End Function

' The control under the pointer loses its look, as when the pointer
' leaves it or the watch stops.
Private Sub ClearPointerTarget()
    Dim componentValue As ReDimUI

    If LenB(mHoverTargetId) > 0 Then
        If TryGetComponent(mHoverTargetId, componentValue) Then
            componentValue.SetPointerLook False, vbNullString, False
        End If
    End If
    mHoverTargetId = vbNullString
    mHoverTargetPart = vbNullString
    mHoverPressedShown = False
End Sub

' The control under a sheet point and its part there. An open list
' draws over everything, so it answers first; then the last control
' created that covers the point, since later shapes draw on top.
Private Sub HitTestPoint( _
    ByVal pointsX As Double, _
    ByVal pointsY As Double, _
    ByRef hitId As String, _
    ByRef hitPart As String _
)
    Dim componentValue As ReDimUI
    Dim topValue As ReDimUI

    For Each componentValue In mComponents
        If componentValue.ListHoldsPoint(pointsX, pointsY) Then
            Set topValue = componentValue
            Exit For
        End If
    Next componentValue
    If topValue Is Nothing Then
        For Each componentValue In mComponents
            If componentValue.CoversPoint(pointsX, pointsY) Then
                Set topValue = componentValue
            End If
        Next componentValue
    End If
    If topValue Is Nothing Then Exit Sub
    hitId = topValue.ComponentId
    hitPart = topValue.PartAtPoint(pointsX, pointsY)
End Sub

' After any toast leaves, survivors renumber to slots 1..N in their current
' order and slide up into the freed positions, the way a notification tray
' behaves. Each sits under the toasts above it, heights and gaps summed,
' since a toast is as tall as its message; the same pass restacks the
' tray when a toast's height changes.
Private Sub CompactToastSlots()
    Dim live As Collection
    Dim componentValue As ReDimUI
    Dim lowest As ReDimUI
    Dim idx As Long
    Dim lowestAt As Long
    Dim assigned As Long
    Dim stackAbove As Double

    Set live = New Collection
    For Each componentValue In mComponents
        If componentValue.IsPendingToast Then live.Add componentValue
    Next componentValue
    ' Collection.Item returns a Variant, and Friend members are invisible
    ' to late binding (error 438), so every candidate goes through a typed
    ' local before any member access. The failure only surfaces with two
    ' or more survivors, when the comparison loop actually runs.
    Dim candidate As ReDimUI
    Do While live.Count > 0
        Set lowest = live.Item(1)
        lowestAt = 1
        For idx = 2 To live.Count
            Set candidate = live.Item(idx)
            If candidate.ToastSlot < lowest.ToastSlot Then
                Set lowest = candidate
                lowestAt = idx
            End If
        Next idx
        assigned = assigned + 1
        lowest.ReslotToast assigned, stackAbove
        stackAbove = stackAbove + lowest.ToastHeight + TOAST_GAP
        live.Remove lowestAt
    Loop
End Sub

' A toast's height changed while drawing; the tray restacks after the
' flush, not in the middle of it.
Friend Sub NoteToastResized()
    mToastRestackPending = True
End Sub

' How far down the tray a slot sits: the live toasts in the slots above
' it, each with its height and gap.
Friend Function ToastStackAbove(ByVal claimantId As String, ByVal slot As Long) As Double
    Dim componentValue As ReDimUI

    For Each componentValue In mComponents
        If componentValue.IsPendingToast Then
            If componentValue.ComponentId <> claimantId Then
                If componentValue.ToastSlot < slot Then
                    ToastStackAbove = ToastStackAbove + componentValue.ToastHeight + TOAST_GAP
                End If
            End If
        End If
    Next componentValue
End Function

Friend Function HasAppWork() As Boolean
    Dim opValue As ReDimUI
    Dim jobValue As ReDimUI
    Dim componentValue As ReDimUI
    Dim focusedId As String

    For Each opValue In mAsyncOps
        If opValue.OpIsRunning Then
            HasAppWork = True
            Exit Function
        End If
    Next opValue
    For Each jobValue In mJobs
        If jobValue.JobIsRunning Then
            HasAppWork = True
            Exit Function
        End If
    Next jobValue
    If NeedsPointerWatch() Then
        HasAppWork = True
        Exit Function
    End If
    ' Keyboard focus keeps the frames coming for its click-away watch. A
    ' dialog's button keeps no such watch, so a dialog waiting alone kept
    ' the 16 ms timer running for nothing; the palette's field keeps one.
    focusedId = ReDimUI.FocusedComponentId
    If ReDimUI.IsComponentFocused(mAppId, focusedId) Then
        If Not IsDialogPart(focusedId) Then
            HasAppWork = True
            Exit Function
        End If
    End If
    For Each componentValue In Tickables()
        If componentValue.NeedsAnimation Then
            HasAppWork = True
            Exit Function
        End If
        If componentValue.IsPendingToast Then
            HasAppWork = True
            Exit Function
        End If
        If componentValue.IsSlideDragging Then
            HasAppWork = True
            Exit Function
        End If
        If componentValue.NeedsDragWatch(mSheet) Then
            HasAppWork = True
            Exit Function
        End If
        If componentValue.NeedsListWatch Then
            HasAppWork = True
            Exit Function
        End If
        If componentValue.NeedsPressWatch Then
            If SheetInFront(Me) Then
                HasAppWork = True
                Exit Function
            End If
        End If
    Next componentValue
End Function

' ---------------------------------------------------------------
' Async ops and jobs
' ---------------------------------------------------------------

Public Function Async(ByVal opId As String) As ReDimUI
    Dim opValue As ReDimUI

    RequireRole ROLE_APP, "Async"
    RequireIdentifier opId, True, "Async", "opId"
    Set opValue = FindKeyed(mAsyncOps, opId)
    If opValue Is Nothing Then
        Set opValue = New ReDimUI
        opValue.ConfigureAsyncOp mAppId, opId
        mAsyncOps.Add opValue, opId
    End If
    Set Async = opValue
End Function

Public Function Job(ByVal jobId As String) As ReDimUI
    Dim jobValue As ReDimUI

    RequireRole ROLE_APP, "Job"
    RequireIdentifier jobId, True, "Job", "jobId"
    Set jobValue = FindKeyed(mJobs, jobId)
    If jobValue Is Nothing Then
        Set jobValue = New ReDimUI
        jobValue.ConfigureJob mAppId, jobId
        mJobs.Add jobValue, jobId
    End If
    Set Job = jobValue
End Function

Private Function FindKeyed( _
    ByVal store As Collection, _
    ByVal lookupKey As String _
) As ReDimUI
    On Error Resume Next
    Set FindKeyed = store.Item(lookupKey)
    On Error GoTo 0
End Function

' An op or job never created has nothing to cancel, as one at rest has
' nothing: a reset that cancels every job needs no error trap.
Public Sub CancelAsync(ByVal opId As String)
    Dim opValue As ReDimUI

    RequireRole ROLE_APP, "CancelAsync"
    Set opValue = FindKeyed(mAsyncOps, opId)
    If Not opValue Is Nothing Then opValue.RequestOpCancel
End Sub

Public Sub CancelJob(ByVal jobId As String)
    Dim jobValue As ReDimUI

    RequireRole ROLE_APP, "CancelJob"
    Set jobValue = FindKeyed(mJobs, jobId)
    If Not jobValue Is Nothing Then jobValue.RequestJobCancel
End Sub

Public Function AsyncError(ByVal opId As String) As String
    Dim opValue As ReDimUI

    RequireRole ROLE_APP, "AsyncError"
    Set opValue = FindKeyed(mAsyncOps, opId)
    If Not opValue Is Nothing Then AsyncError = opValue.OpLastError
End Function


' =====================================================================
' Component configuration and fluent surface
' =====================================================================

Friend Sub ConfigureComponent( _
    ByVal ownerAppId As String, _
    ByVal targetComponentId As String, _
    ByVal kindCode As Long _
)
    mRole = ROLE_COMPONENT
    mOwnerAppId = ownerAppId
    mComponentId = targetComponentId
    mKind = kindCode
    mFollowPending = True
    mVisible = True
    mEnabled = True
    mFillColor = -1
    mTextColor = -1
    mFontSize = 0
    Select Case kindCode
        Case KIND_BUTTON
            mWidth = 96: mHeight = 32
        Case KIND_LABEL
            mWidth = 200: mHeight = 20
        Case KIND_CARD
            mWidth = 200: mHeight = 110
        Case KIND_SPINNER
            mWidth = 24: mHeight = 24
            mVisible = False
        Case KIND_PROGRESS
            mWidth = 200: mHeight = 12
        Case KIND_TOGGLE
            mWidth = 44: mHeight = 22
        Case KIND_INPUT
            mWidth = 140: mHeight = 20
        Case KIND_COMBO
            mWidth = 150: mHeight = 20
            mListRows = DEFAULT_LIST_ROWS
        Case KIND_SELECT
            mWidth = 130: mHeight = 24
            mListRows = DEFAULT_LIST_ROWS
        Case KIND_TICKBOX
            mWidth = 130: mHeight = 18
        Case KIND_RADIO
            mWidth = 140: mHeight = 60
        Case KIND_STEPPER
            mWidth = 120: mHeight = 24
            mSliderMin = 0: mSliderMax = 100: mSliderStep = 1
        Case KIND_SLIDEBAR
            mWidth = 160: mHeight = 18
            mSliderMin = 0: mSliderMax = 100: mSliderStep = 1
        Case KIND_TOAST
            mWidth = 240: mHeight = 40
        Case KIND_TRANSFER
            mWidth = 360: mHeight = 140
        Case KIND_CHECKLIST
            mWidth = 170: mHeight = 100
            mSelectAllRow = True
        Case KIND_IMAGE
            mWidth = 120: mHeight = 80
        Case KIND_SKELETON
            mWidth = 200: mHeight = 60
        Case KIND_DATE
            mWidth = 130: mHeight = 24
        Case KIND_TABLE
            mWidth = 420: mHeight = 200
        Case KIND_BADGE
            mWidth = 0: mHeight = 18
        Case KIND_SPARKLINE
            mWidth = 120: mHeight = 32
        Case KIND_STACK
            mWidth = 300: mHeight = 0
            mStackGap = 8
            mStackLaidGen = -1
            mAppliedStackShown = True
        Case KIND_EXPANDER
            mWidth = 300: mHeight = 28
            mFontBold = True
            mAppliedPanelTab = -2
        Case KIND_TABS
            mWidth = 360: mHeight = 32
            mValue = 1
            mAppliedPanelTab = -2
        Case Else
            mWidth = 120: mHeight = 24
    End Select
    mLeft = 10: mTop = 10
End Sub

Public Property Get ComponentId() As String
    RequireRole ROLE_COMPONENT, "ComponentId"
    ComponentId = mComponentId
End Property

Friend Property Get ComponentKind() As Long
    ComponentKind = mKind
End Property

Friend Property Get IsTickable() As Boolean
    Select Case mKind
        Case KIND_SPINNER, KIND_TOAST, KIND_SLIDEBAR, KIND_INPUT, KIND_COMBO, _
            KIND_SELECT, KIND_STEPPER, KIND_TRANSFER, KIND_SKELETON, KIND_TABLE, _
            KIND_RADIO, KIND_CHECKLIST
            IsTickable = True
        Case KIND_TOGGLE, KIND_TABS
            ' Only while a knob or a tab bar glides.
            IsTickable = (LenB(mGlidePart) > 0)
        Case KIND_DATE
            ' Only while the calendar is open, for its click-away watch.
            IsTickable = mSelectOpen
    End Select
End Property

Public Property Get OwnerApp() As ReDimUI
    RequireRole ROLE_COMPONENT, "OwnerApp"
    Set OwnerApp = ReDimUI.App(mOwnerAppId)
End Property

Public Function At(ByVal rangeAddress As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "At"
    mAnchor = rangeAddress
    ' A range replaces any Below or RightOf, as AtRect does.
    mRelMode = REL_NONE
    Touch
    Set At = Me
End Function

Public Function AtRect( _
    ByVal leftPoints As Double, _
    ByVal topPoints As Double, _
    ByVal widthPoints As Double, _
    ByVal heightPoints As Double _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "AtRect"
    mAnchor = vbNullString
    mRelMode = REL_NONE
    mLeft = leftPoints
    mTop = topPoints
    TakeSize widthPoints, heightPoints
    Touch
    Set AtRect = Me
End Function

' Relative placement: position under another component, left edges aligned,
' keeping this component's own size.
Public Function Below( _
    ByVal otherComponentId As String, _
    Optional ByVal gapPoints As Double = 8 _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "Below"
    PlaceRelative REL_BELOW, otherComponentId, gapPoints
    Set Below = Me
End Function

' Relative placement: position to the right of another component, top edges
' aligned, keeping this component's own size.
Public Function RightOf( _
    ByVal otherComponentId As String, _
    Optional ByVal gapPoints As Double = 8 _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "RightOf"
    PlaceRelative REL_RIGHT_OF, otherComponentId, gapPoints
    Set RightOf = Me
End Function

Private Sub PlaceRelative( _
    ByVal relModeWanted As Long, _
    ByVal otherComponentId As String, _
    ByVal gapPoints As Double _
)
    mRelMode = relModeWanted
    mRelTargetId = otherComponentId
    mRelGap = gapPoints
    mAnchor = vbNullString
    OwnerApp.NoteAnchor otherComponentId, mComponentId
    Touch
End Sub

Public Function Sized( _
    ByVal widthPoints As Double, _
    ByVal heightPoints As Double _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "Sized"
    TakeSize widthPoints, heightPoints
    Touch
    Set Sized = Me
End Function

' A size given to the control: a stack given no width sizes itself to
' its members, and growth from AutoGrow starts over.
Private Sub TakeSize(ByVal widthPoints As Double, ByVal heightPoints As Double)
    mWidth = widthPoints
    mHeight = heightPoints
    ' A width given now is the control's own, whatever a stack stretched.
    mStretched = False
    mGrowAdded = 0
    If mKind = KIND_STACK Then
        mStackAutoWidth = (widthPoints <= 0)
        MarkStackStale
    End If
End Sub

Public Function Text(ByVal displayText As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Text"
    mText = displayText
    Touch
    Set Text = Me
End Function

' What a busy button shows, the Working UI text unless given; ""
' keeps the button's own text.
Public Function BusyText(ByVal displayText As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "BusyText"
    mBusyText = displayText
    mBusyTextGiven = True
    Set BusyText = Me
End Function

Public Function FontSize(ByVal fontPoints As Double) As ReDimUI
    RequireRole ROLE_COMPONENT, "FontSize"
    mFontSize = fontPoints
    Touch
    Set FontSize = Me
End Function

Public Function Bold(Optional ByVal flag As Boolean = True) As ReDimUI
    RequireRole ROLE_COMPONENT, "Bold"
    mFontBold = flag
    Touch
    Set Bold = Me
End Function

Public Function Fill(ByVal fillRgb As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "Fill"
    mFillColor = fillRgb
    mStyleVariant = VARIANT_NEUTRAL
    Touch
    Set Fill = Me
End Function

Public Function TextColor(ByVal inkRgb As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "TextColor"
    mTextColor = inkRgb
    Touch
    Set TextColor = Me
End Function

' The image's source file path. Loaded once per distinct path, embedded
' with the workbook, stretched to the declared rectangle.
Public Function Source(ByVal picturePath As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Source"
    mImageSource = picturePath
    Touch
    Set Source = Me
End Function

' Drives the image source from a state key, like the other bindings.
Public Function BindSource(ByVal stateKey As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "BindSource"
    mBindSourceKey = stateKey
    Touch
    Set BindSource = Me
End Function

' Multi-line editing for a float TextInput: Enter inserts a newline,
' and committing moves to Tab, Ctrl+Enter, or clicking away. Esc still
' reverts. Size the rectangle for the lines you expect.
Public Function MultiLine(Optional ByVal multiLineOn As Boolean = True) As ReDimUI
    RequireKind KIND_INPUT, "MultiLine"
    mMultiLine = multiLineOn
    ' The face anchors its text to the top or the middle only when styled
    ' in full, as a field drawn once before this call is not.
    mAppliedValid = False
    Touch
    Set MultiLine = Me
End Function

' A multi-line float TextInput grows with its text from the height it was
' given, a line at a time up to maxLines, and shrinks back as lines go;
' components placed Below it move with it. AutoGrow turns MultiLine on,
' and 0 turns growing off.
Public Function AutoGrow(Optional ByVal maxLines As Long = 6) As ReDimUI
    RequireKind KIND_INPUT, "AutoGrow"
    If maxLines < 0 Then
        RaiseError ERROR_INVALID_ARGUMENT, "AutoGrow", _
            "maxLines must be 0 or more."
    End If
    mAutoGrowLines = maxLines
    If maxLines > 0 Then mMultiLine = True
    mAppliedValid = False
    Touch
    Set AutoGrow = Me
End Function

Public Function Primary() As ReDimUI
    Set Primary = SetVariant(VARIANT_PRIMARY)
End Function

Public Function Secondary() As ReDimUI
    Set Secondary = SetVariant(VARIANT_SECONDARY)
End Function

Public Function Success() As ReDimUI
    Set Success = SetVariant(VARIANT_SUCCESS)
End Function

Public Function Danger() As ReDimUI
    Set Danger = SetVariant(VARIANT_DANGER)
End Function

' Amber, for actions that need care. On a toast it is the warning tone.
Public Function Warning() As ReDimUI
    Set Warning = SetVariant(VARIANT_WARNING)
End Function

Private Function SetVariant(ByVal variantCode As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "Variant"
    mStyleVariant = variantCode
    mVariantChosen = True
    Touch
    Set SetVariant = Me
End Function

Public Function Visible(ByVal flag As Boolean) As ReDimUI
    RequireRole ROLE_COMPONENT, "Visible"
    ' While its tab hides the control, the flag waits for the tab.
    If mTabShut Then
        mVisibleBeforeTab = flag
    Else
        mVisible = flag
    End If
    Touch
    Set Visible = Me
End Function

Public Function Enabled(ByVal flag As Boolean) As ReDimUI
    RequireRole ROLE_COMPONENT, "Enabled"
    mEnabled = flag
    Touch
    Set Enabled = Me
End Function

' Puts the control on a Tabs control's panel: it shows only while tab
' tabNumber is the one shown, and hides with the Tabs control. Visible
' still decides whether it shows on its tab; OnTab "" takes it off.
Public Function OnTab(ByVal tabsId As String, ByVal tabNumber As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "OnTab"
    mTabOwnerId = tabsId
    mTabNumber = tabNumber
    Touch
    Set OnTab = Me
End Function

' The control's tab moved: a tab inserted at or before it (a step of 1),
' or one removed before it (-1); its own tab removed leaves it on none,
' hidden.
Friend Sub ShiftTabNumber(ByVal atPosition As Long, ByVal stepSize As Long)
    If stepSize > 0 Then
        If mTabNumber >= atPosition Then mTabNumber = mTabNumber + 1
    ElseIf mTabNumber = atPosition Then
        mTabNumber = 0
    ElseIf mTabNumber > atPosition Then
        mTabNumber = mTabNumber - 1
    End If
End Sub

' A toast's action button, such as Undo: a click dismisses the toast and
' runs handlerProc. A toast with an action stays four seconds longer.
Public Function Action(ByVal actionLabel As String, ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Action"
    If mKind <> KIND_TOAST Then
        RaiseError ERROR_INVALID_ARGUMENT, "Action", "Action applies to toasts."
    End If
    If LenB(mToastActionLabel) = 0 Then mExpiresAtMs = mExpiresAtMs + 4000
    mToastActionLabel = actionLabel
    mToastActionProc = handlerProc
    Touch
    Set Action = Me
End Function

' The border of a toast's action button, an RGB color; the theme's accent
' until set.
Public Function ActionBorder(ByVal borderRgb As Long) As ReDimUI
    RequireToastKind "ActionBorder"
    mToastActionBorder = borderRgb
    Touch
    Set ActionBorder = Me
End Function

' The narrowest and widest a toast may be, in points. A toast fits its
' message between the two and wraps past the widest; both are 240 until
' set, a fixed width. A MinWidth under the MaxWidth lets a short message
' make a narrow toast, and a MinWidth over it fixes the wider width.
Public Function MinWidth(ByVal widthPoints As Double) As ReDimUI
    RequireToastKind "MinWidth"
    mToastMinWidth = widthPoints
    Touch
    Set MinWidth = Me
End Function

Public Function MaxWidth(ByVal widthPoints As Double) As ReDimUI
    RequireToastKind "MaxWidth"
    mToastMaxWidth = widthPoints
    Touch
    Set MaxWidth = Me
End Function

' The tallest a toast grows to fit a wrapped message, in points, 160
' until set; a longer message ends in an ellipsis. Never less than one
' line's 40 points.
Public Function MaxHeight(ByVal heightPoints As Double) As ReDimUI
    RequireToastKind "MaxHeight"
    mToastMaxHeight = heightPoints
    Touch
    Set MaxHeight = Me
End Function

Private Sub RequireToastKind(ByVal memberName As String)
    RequireRole ROLE_COMPONENT, memberName
    If mKind <> KIND_TOAST Then
        RaiseError ERROR_INVALID_ARGUMENT, memberName, memberName & " applies to toasts."
    End If
End Sub

' Tab order: positive values come first, ascending; the rest follow in
' creation order; -1 takes the control out of Tab while Focus still
' reaches it.
Public Function TabIndex(ByVal tabSlot As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "TabIndex"
    mTabIndex = tabSlot
    Set TabIndex = Me
End Function

' Gives the control keyboard focus and scrolls it into view: the way in
' from code, since a click focuses only text fields.
Public Function Focus() As ReDimUI
    RequireRole ROLE_COMPONENT, "Focus"
    If IsFocusable() Then
        TakeFocus OwnerApp, False
        ScrollIntoSight
    End If
    Set Focus = Me
End Function

' Alt plus this letter or digit clicks the control while its sheet is
' active, and the first matching character of its text is underlined.
' It goes on a control a click acts on, as Shortcut does; an ampersand
' in the text stays literal.
Public Function AccessKey(ByVal keyLetter As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "AccessKey"
    If Len(keyLetter) > 1 Or Not LCase$(keyLetter & "a") Like "[a-z0-9]*" Then
        RaiseError ERROR_INVALID_ARGUMENT, "AccessKey", _
            "AccessKey takes one letter or digit."
    End If
    If LenB(keyLetter) > 0 Then RequireWholeClick "AccessKey"
    mAccessKey = LCase$(keyLetter)
    Touch
    ReDimUI.RefreshAccessKeys
    Set AccessKey = Me
End Function

Friend Property Get AccessKeyLetter() As String
    AccessKeyLetter = mAccessKey
End Property

' A key that clicks the control stands in for one click on the whole of
' it; a radio group, a list, a table, or a slider has no such click, and
' its first row or part would take the key.
Private Sub RequireWholeClick(ByVal memberName As String)
    Select Case mKind
        Case KIND_BUTTON, KIND_TOGGLE, KIND_TICKBOX, KIND_EXPANDER, KIND_SELECT, _
            KIND_COMBO, KIND_DATE, KIND_INPUT, KIND_IMAGE, KIND_LABEL, KIND_CARD
        Case Else
            RaiseError ERROR_INVALID_OPERATION, memberName, memberName & " applies to a " & _
                "control a click acts on: a Button, Toggle, TickBox, Expander, SelectBox, " & _
                "MenuButton, ComboBox, DatePicker, TextInput, Image, Label, or Card."
    End Select
End Sub

' A keyboard shortcut that clicks the control while its sheet is in
' front, as an Application.OnKey code: "^s" for Ctrl+S, "^+e" for
' Ctrl+Shift+E, "{F5}" for F5. It needs Ctrl or Alt, or is a function key,
' so it never takes a key a focused field types; "" removes it. The
' control's tooltip and alternative text name it. It goes on a control a
' click acts on as a whole; a slider or a list has no one click to give.
Public Function Shortcut(ByVal keyCode As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Shortcut"
    If LenB(keyCode) > 0 Then
        RequireWholeClick "Shortcut"
        If Not ShortcutCodeValid(keyCode) Then
            RaiseError ERROR_INVALID_ARGUMENT, "Shortcut", "Shortcut takes an " & _
                "Application.OnKey code with Ctrl or Alt, such as ""^s"", or a function " & _
                "key from ""{F1}"" to ""{F15}"". Ctrl+Alt takes only a named key, " & _
                "such as ""^%{DEL}"", since many keyboards type characters with it."
        End If
    End If
    mShortcut = CanonicalShortcut(keyCode)
    If LenB(keyCode) > 0 Then OwnerApp.NoteTooltips
    Touch
    ReDimUI.RefreshAccessKeys LenB(keyCode) > 0
    Set Shortcut = Me
End Function

Friend Property Get ShortcutCode() As String
    ShortcutCode = mShortcut
End Property

' Ctrl or Alt with a key, or a function key from F1 to F15 alone. A key
' is a character OnKey reads as itself, "~" for Enter, a key name OnKey
' knows in braces, or one of OnKey's own signs in braces. Ctrl+Alt takes
' only a named key: Windows sends AltGr as Ctrl+Alt, so on many layouts
' Ctrl+Alt with a character types one. A quote or an apostrophe would
' break the OnKey procedure string, and a space names no key.
Private Function ShortcutCodeValid(ByVal keyCode As String) As Boolean
    Dim pos As Long
    Dim modifiers As String
    Dim keyPart As String
    Dim keyName As String
    Dim namedKey As Boolean
    Dim functionKey As Boolean

    If InStr(keyCode, """") > 0 Or InStr(keyCode, "'") > 0 Then Exit Function
    pos = 1
    Do While pos <= Len(keyCode)
        If InStr("^%+", Mid$(keyCode, pos, 1)) = 0 Then Exit Do
        If InStr(modifiers, Mid$(keyCode, pos, 1)) > 0 Then Exit Function
        modifiers = modifiers & Mid$(keyCode, pos, 1)
        pos = pos + 1
    Loop
    keyPart = Mid$(keyCode, pos)
    If Len(keyPart) = 1 Then
        If InStr("(){}[] ", keyPart) > 0 Then Exit Function
        namedKey = (keyPart = "~")
    ElseIf Len(keyPart) > 2 And Left$(keyPart, 1) = "{" And Right$(keyPart, 1) = "}" Then
        keyName = UCase$(Mid$(keyPart, 2, Len(keyPart) - 2))
        Select Case keyName
            Case "BACKSPACE", "BS", "BKSP", "BREAK", "CAPSLOCK", "CLEAR", "DELETE", "DEL", _
                "DOWN", "END", "ENTER", "ESCAPE", "ESC", "HELP", "HOME", "INSERT", "INS", _
                "LEFT", "NUMLOCK", "PGDN", "PGUP", "RETURN", "RIGHT", "SCROLLLOCK", "TAB", "UP"
                namedKey = True
            Case "+", "^", "%", "~", "(", ")", "{", "}", "[", "]"
            Case Else
                If Not (keyName Like "F#" Or keyName Like "F1#") Then Exit Function
                If Val(Mid$(keyName, 2)) < 1 Or Val(Mid$(keyName, 2)) > 15 Then Exit Function
                namedKey = True
                functionKey = True
        End Select
    Else
        Exit Function
    End If
    If functionKey Then
        ShortcutCodeValid = True
    ElseIf InStr(modifiers, "^") > 0 And InStr(modifiers, "%") > 0 Then
        ShortcutCodeValid = namedKey
    Else
        ShortcutCodeValid = (InStr(modifiers, "^") > 0 Or InStr(modifiers, "%") > 0)
    End If
End Function

' A shortcut's OnKey code in the one spelling the key capture uses:
' modifiers in the order Ctrl, Alt, Shift, and a key with several names
' by the capture's, so "+^{DELETE}" is "^+{DEL}". Spelled another way, a
' shortcut never matched the key a focused control captured.
Private Function CanonicalShortcut(ByVal keyCode As String) As String
    Dim pos As Long
    Dim modifiers As String
    Dim keyPart As String

    pos = 1
    Do While pos <= Len(keyCode)
        If InStr("^%+", Mid$(keyCode, pos, 1)) = 0 Then Exit Do
        modifiers = modifiers & Mid$(keyCode, pos, 1)
        pos = pos + 1
    Loop
    keyPart = Mid$(keyCode, pos)
    If Len(keyPart) > 2 And Left$(keyPart, 1) = "{" And Right$(keyPart, 1) = "}" Then
        Select Case UCase$(Mid$(keyPart, 2, Len(keyPart) - 2))
            Case "BACKSPACE", "BKSP", "BS"
                keyPart = "{BS}"
            Case "DELETE", "DEL"
                keyPart = "{DEL}"
            Case "ESCAPE", "ESC"
                keyPart = "{ESC}"
            Case "INSERT", "INS"
                keyPart = "{INSERT}"
            Case "RETURN"
                keyPart = "~"
            Case Else
                keyPart = "{" & UCase$(Mid$(keyPart, 2, Len(keyPart) - 2)) & "}"
        End Select
    End If
    If InStr(modifiers, "^") > 0 Then CanonicalShortcut = "^"
    If InStr(modifiers, "%") > 0 Then CanonicalShortcut = CanonicalShortcut & "%"
    If InStr(modifiers, "+") > 0 Then CanonicalShortcut = CanonicalShortcut & "+"
    CanonicalShortcut = CanonicalShortcut & keyPart
End Function

' A shortcut's OnKey code as people read it: "^+s" is Ctrl+Shift+S, "{F5}"
' is F5, "%{DEL}" is Alt+Del.
Private Function ShortcutLabel(ByVal keyCode As String) As String
    Dim pos As Long
    Dim modifiers As String
    Dim keyPart As String

    pos = 1
    Do While pos <= Len(keyCode)
        If InStr("^%+", Mid$(keyCode, pos, 1)) = 0 Then Exit Do
        modifiers = modifiers & Mid$(keyCode, pos, 1)
        pos = pos + 1
    Loop
    keyPart = Mid$(keyCode, pos)
    If Len(keyPart) > 2 And Left$(keyPart, 1) = "{" And Right$(keyPart, 1) = "}" Then
        keyPart = Mid$(keyPart, 2, Len(keyPart) - 2)
        Select Case UCase$(keyPart)
            Case "DEL", "DELETE"
                keyPart = "Del"
            Case "BS", "BACKSPACE"
                keyPart = "Backspace"
            Case "ESC", "ESCAPE"
                keyPart = "Esc"
            Case "INSERT", "INS"
                keyPart = "Ins"
            Case "PGUP"
                keyPart = "PgUp"
            Case "PGDN"
                keyPart = "PgDn"
            Case Else
                If UCase$(keyPart) Like "F#" Or UCase$(keyPart) Like "F##" Or Len(keyPart) = 1 Then
                    keyPart = UCase$(keyPart)
                Else
                    keyPart = UCase$(Left$(keyPart, 1)) & LCase$(Mid$(keyPart, 2))
                End If
        End Select
    ElseIf keyPart = "~" Then
        keyPart = "Enter"
    Else
        keyPart = UCase$(keyPart)
    End If
    If InStr(modifiers, "^") > 0 Then ShortcutLabel = "Ctrl+"
    If InStr(modifiers, "%") > 0 Then ShortcutLabel = ShortcutLabel & "Alt+"
    If InStr(modifiers, "+") > 0 Then ShortcutLabel = ShortcutLabel & "Shift+"
    ShortcutLabel = ShortcutLabel & keyPart
End Function

' Shows a float TextInput's characters as dots, as a password box does.
' Copying and cutting take nothing; the text still reads through
' InputValue and writes to WritesTo.
Public Function Masked(Optional ByVal maskedOn As Boolean = True) As ReDimUI
    RequireKind KIND_INPUT, "Masked"
    mMasked = maskedOn
    Touch
    Set Masked = Me
End Function

' A float TextInput or ComboBox shows a clear button inside its right
' end while it holds text. A click on it empties the field and leaves
' it focused; the emptied value commits when focus leaves.
Public Function Clearable(Optional ByVal clearOn As Boolean = True) As ReDimUI
    RequireRole ROLE_COMPONENT, "Clearable"
    RequireFieldKind "Clearable"
    mClearable = clearOn
    Touch
    Set Clearable = Me
End Function

' A float ComboBox that commits only its items: a commit takes the item
' the text names or begins, in the item's spelling, keeps an empty text,
' and otherwise goes back to the text the field had when focus arrived.
' A cell-backed combo's cell is Excel's to restrict, with data validation.
Public Function RestrictToItems(Optional ByVal restrictOn As Boolean = True) As ReDimUI
    RequireKind KIND_COMBO, "RestrictToItems"
    mRestrictToItems = restrictOn
    Set RestrictToItems = Me
End Function

' A caption above the control, in small text; leave room for it above
' the control's rectangle.
Public Function Caption(ByVal captionWords As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Caption"
    mCaptionText = captionWords
    Touch
    Set Caption = Me
End Function

' Helper text below the control in muted ink. A float field's validation
' or error message takes its place while one shows.
Public Function Hint(ByVal hintText As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Hint"
    mHintText = hintText
    Touch
    Set Hint = Me
End Function

' Marks the control required: an asterisk after its caption, in the
' danger color. A float TextInput or ComboBox committed empty, or a
' SelectBox, DatePicker, or RadioGroup with nothing picked when
' ValidateAll runs, shows emptyMessage as its validation message, the
' Required UI text unless given; a pick takes it down.
Public Function Required( _
    Optional ByVal requiredOn As Boolean = True, _
    Optional ByVal emptyMessage As String _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "Required"
    mRequired = requiredOn
    mRequiredMessage = emptyMessage
    Touch
    Set Required = Me
End Function

' An error from outside the field, a server's answer for one: a float
' TextInput or ComboBox shows it with a danger border until it is set
' to "". A validation message shows in its place while there is one.
Public Function ErrorText(ByVal messageText As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "ErrorText"
    If mKind <> KIND_INPUT And mKind <> KIND_COMBO And Not IsPickKind() Then
        RaiseError ERROR_INVALID_OPERATION, "ErrorText", _
            "ErrorText applies to a TextInput, ComboBox, SelectBox, DatePicker, or RadioGroup."
    End If
    mErrorText = messageText
    Touch
    Set ErrorText = Me
End Function

' The text lines a Skeleton stands in for, drawn as bars with the last
' one shorter; 0 draws one block.
Public Function SkeletonLines(ByVal lineCount As Long) As ReDimUI
    RequireKind KIND_SKELETON, "SkeletonLines"
    If lineCount < 0 Then lineCount = 0
    mSkeletonLines = lineCount
    Touch
    Set SkeletonLines = Me
End Function

' Sets the date a DatePicker shows, as a program change: nothing is
' written to WritesTo and OnChange does not fire. Any time of day is
' dropped; Value 0 clears the date.
Public Function PickDate(ByVal chosenDate As Date) As ReDimUI
    RequireKind KIND_DATE, "PickDate"
    mValue = CDbl(DayOnly(chosenDate))
    If mValidationLive Then RecheckPick OwnerApp
    Touch
    Set PickDate = Me
End Function

' The date a DatePicker holds, as a Date, or Empty while none is picked.
Public Property Get PickedDate() As Variant
    RequireKind KIND_DATE, "PickedDate"
    If mValue <> 0 Then PickedDate = CDate(mValue)
End Property

' The earliest and latest days the calendar picks; days outside read
' muted and take no clicks. A side left out stays open. A latest day
' before the earliest raises, as SliderRange's reversed ends do, where
' it left every day muted and the arrows dead.
Public Function DateRange( _
    Optional ByVal earliest As Variant, _
    Optional ByVal latest As Variant _
) As ReDimUI
    Dim earliestDay As Date
    Dim latestDay As Date

    RequireKind KIND_DATE, "DateRange"
    If Not IsMissing(earliest) Then earliestDay = DayOnly(CDate(earliest))
    If Not IsMissing(latest) Then latestDay = DayOnly(CDate(latest))
    If earliestDay <> 0 And latestDay <> 0 And latestDay < earliestDay Then
        RaiseError ERROR_INVALID_ARGUMENT, "DateRange", _
            "the latest day must not come before the earliest."
    End If
    mDateEarliest = earliestDay
    mDateLatest = latestDay
    ' An open calendar moves into the new range, as one opening does: left
    ' on a month the range leaves no day of, both its arrows read muted.
    If mSelectOpen Then
        mCalendarCursor = DayClamped(mCalendarCursor)
        mCalendarMonth = DateSerial(Year(mCalendarCursor), Month(mCalendarCursor), 1)
    End If
    Touch
    Set DateRange = Me
End Function

' The face's Format$ pattern, such as "yyyy-mm-dd" or "d mmm yyyy";
' the system's short date by default, and "" goes back to it.
Public Function DateFormat(ByVal formatPattern As String) As ReDimUI
    RequireKind KIND_DATE, "DateFormat"
    mDateFormat = formatPattern
    Touch
    Set DateFormat = Me
End Function

' The header of each column, which also sets how many columns the table
' has; rows already held keep their cells in the columns that remain.
Public Function Columns(ParamArray heads() As Variant) As ReDimUI
    Dim colNo As Long

    RequireKind KIND_TABLE, "Columns"
    ResizeTableColumns UBound(heads) - LBound(heads) + 1
    For colNo = 1 To mTableCols
        mTableHeads(colNo) = CStr(heads(LBound(heads) + colNo - 1))
    Next colNo
    TableChanged
    Set Columns = Me
End Function

' Appends a row, one value per column in order; missing values leave
' their cells empty and extra ones are dropped. A table with no columns
' yet takes one per value.
Public Function AddRow(ParamArray rowCells() As Variant) As ReDimUI
    Dim colNo As Long
    Dim valueTotal As Long

    RequireKind KIND_TABLE, "AddRow"
    valueTotal = UBound(rowCells) - LBound(rowCells) + 1
    If mTableCols = 0 Then ResizeTableColumns valueTotal
    If mTableCols = 0 Then
        Set AddRow = Me
        Exit Function
    End If
    EnsureTableRoom mTableRows + 1
    mTableRows = mTableRows + 1
    For colNo = 1 To mTableCols
        If colNo <= valueTotal Then
            mTableCells(colNo, mTableRows) = rowCells(LBound(rowCells) + colNo - 1)
        Else
            mTableCells(colNo, mTableRows) = Empty
        End If
    Next colNo
    TableChanged
    Set AddRow = Me
End Function

' Replaces the rows from a Range or a two-dimensional array. With
' firstRowHeads the first row names the columns; without it, a table
' that already has as many columns keeps their headers.
Public Function TableFrom( _
    ByVal tableSource As Variant, _
    Optional ByVal firstRowHeads As Boolean = True _
) As ReDimUI
    Dim grid As Variant
    Dim rowLow As Long
    Dim colLow As Long
    Dim sourceRows As Long
    Dim sourceCols As Long
    Dim rowNo As Long
    Dim colNo As Long
    Dim skipRows As Long
    Dim rankFailed As Boolean

    RequireKind KIND_TABLE, "TableFrom"
    If IsObject(tableSource) Then
        If Not TypeOf tableSource Is Range Then rankFailed = True
    ElseIf Not IsArrayValue(tableSource) Then
        rankFailed = True
    End If
    If Not rankFailed Then
        If IsObject(tableSource) Then
            If tableSource.Cells.CountLarge = 1 Then
                ReDim grid(1 To 1, 1 To 1)
                grid(1, 1) = tableSource.Value
            Else
                grid = tableSource.Value
            End If
        Else
            grid = tableSource
        End If
        On Error Resume Next
        colLow = LBound(grid, 2)
        rankFailed = (Err.Number <> 0)
        On Error GoTo 0
    End If
    If rankFailed Then
        RaiseError ERROR_INVALID_ARGUMENT, "TableFrom", _
            "TableFrom takes a Range or a two-dimensional array."
    End If
    rowLow = LBound(grid, 1)
    sourceRows = UBound(grid, 1) - rowLow + 1
    sourceCols = UBound(grid, 2) - colLow + 1
    If firstRowHeads Then skipRows = 1
    If firstRowHeads Or sourceCols <> mTableCols Then
        ResizeTableColumns sourceCols
        For colNo = 1 To sourceCols
            If firstRowHeads Then
                mTableHeads(colNo) = TableCellText(0, grid(rowLow, colLow + colNo - 1))
            Else
                mTableHeads(colNo) = Phrase(UI_COLUMN, colNo)
            End If
        Next colNo
    End If
    mTableRows = 0
    If sourceRows - skipRows > 0 Then
        EnsureTableRoom sourceRows - skipRows
        For rowNo = 1 + skipRows To sourceRows
            mTableRows = mTableRows + 1
            For colNo = 1 To sourceCols
                mTableCells(colNo, mTableRows) = grid(rowLow + rowNo - 1, colLow + colNo - 1)
            Next colNo
        Next rowNo
    End If
    mValue = 0
    mTableOffset = 0
    TableChanged
    Set TableFrom = Me
End Function

' Drops every row and the selection; the columns stay.
Public Function ClearRows() As ReDimUI
    RequireKind KIND_TABLE, "ClearRows"
    mTableRows = 0
    mValue = 0
    mTableOffset = 0
    TableChanged
    Set ClearRows = Me
End Function

' Column widths in points, in column order; 0 or a column left out
' shares the width left over by the length of its content.
Public Function ColumnWidths(ParamArray columnPoints() As Variant) As ReDimUI
    Dim colNo As Long
    Dim givenTotal As Long

    RequireKind KIND_TABLE, "ColumnWidths"
    ' Widths given before the columns come wait for them.
    givenTotal = UBound(columnPoints) - LBound(columnPoints) + 1
    HoldColumnSettings givenTotal
    For colNo = 1 To HeldColumnSettings()
        mColumnPoints(colNo) = 0
        If colNo <= givenTotal Then
            mColumnPoints(colNo) = CDbl(columnPoints(LBound(columnPoints) + colNo - 1))
        End If
    Next colNo
    mColumnLayoutKey = vbNullString
    Touch
    Set ColumnWidths = Me
End Function

' How a column shows its values, as a Format$ pattern such as "#,##0.00"
' or "yyyy-mm-dd"; sorting still compares the values themselves.
Public Function ColumnFormat( _
    ByVal columnNumber As Long, _
    ByVal formatPattern As String _
) As ReDimUI
    RequireKind KIND_TABLE, "ColumnFormat"
    ' A format given before its column comes waits for it; a sheet has no
    ' column past 16384.
    If columnNumber >= 1 And columnNumber <= 16384 Then
        HoldColumnSettings columnNumber
        mColumnFormats(columnNumber) = formatPattern
        mColumnLayoutKey = vbNullString
        ' A filter matches cells as shown, so a new format filters anew.
        mTableShownKey = vbNullString
        Touch
    End If
    Set ColumnFormat = Me
End Function

' Sorts the rows by a column, as a click on its header does, without
' firing anything; 0 goes back to the order the rows came in.
Public Function SortBy( _
    ByVal columnNumber As Long, _
    Optional ByVal sortDescending As Boolean = False _
) As ReDimUI
    RequireKind KIND_TABLE, "SortBy"
    If columnNumber < 0 Or columnNumber > mTableCols Then columnNumber = 0
    mSortColumn = columnNumber
    mSortDescending = sortDescending And columnNumber > 0
    mTableOrderCurrent = False
    mTableOffset = 0
    Touch
    Set SortBy = Me
End Function

' The words the empty row shows while the table holds no rows.
Public Function EmptyText(ByVal emptyWords As String) As ReDimUI
    RequireKind KIND_TABLE, "EmptyText"
    mTableEmptyText = emptyWords
    Touch
    Set EmptyText = Me
End Function

' The Public procedure a double click on a row, or Enter on the
' selected row while the table has the keys, runs, with the table as
' ReDimUI.Sender and the row in its CurrentValue.
Public Function OnRowOpen(ByVal handlerProc As String) As ReDimUI
    RequireKind KIND_TABLE, "OnRowOpen"
    mRowOpenProc = handlerProc
    Set OnRowOpen = Me
End Function

' Filters the rows from code, as typing does while the table has the
' keys: a row shows when any of its cells, as shown, holds the text,
' case aside. "" shows every row.
Public Function FilterRows(ByVal filterText As String) As ReDimUI
    RequireKind KIND_TABLE, "FilterRows"
    SetTableFilter filterText
    Set FilterRows = Me
End Function

' Filters the rows by a state key's text, as typing does: a row shows when
' any of its cells, as shown, holds the text, case aside. The key is
' written by a search field (WritesTo with WritesLive), code, or anything
' else; an empty key shows every row. "" stops following a key.
Public Function FilterBy(ByVal stateKey As String) As ReDimUI
    RequireKind KIND_TABLE, "FilterBy"
    mFilterByKey = stateKey
    Touch
    Set FilterBy = Me
End Function

' Filters the rows by one column against a state key: a row shows when
' the column's cell, as shown, is the key's text, case aside, or any one
' of the values a check list or transfer list joins into the key with
' ", ". An empty key, or one holding allWord (such as "All"), lifts the
' filter. A stateKey of "" drops the column's filter.
Public Function FilterColumn( _
    ByVal columnNumber As Long, _
    ByVal stateKey As String, _
    Optional ByVal allWord As String _
) As ReDimUI
    Dim idx As Long

    RequireKind KIND_TABLE, "FilterColumn"
    If columnNumber < 1 Then
        RaiseError ERROR_INVALID_ARGUMENT, "FilterColumn", "Columns number from 1."
    End If
    If mColumnFilters Is Nothing Then Set mColumnFilters = New Collection
    For idx = mColumnFilters.Count To 1 Step -1
        If mColumnFilters.Item(idx)(0) = columnNumber Then mColumnFilters.Remove idx
    Next idx
    If LenB(stateKey) > 0 Then mColumnFilters.Add Array(columnNumber, stateKey, allWord)
    Touch
    Set FilterColumn = Me
End Function

' Writes the header and the rows the table shows, filtered and sorted,
' to the sheet from exportAnchor's top-left cell down, values as they
' are, in one write.
Public Function ExportTo(ByVal exportAnchor As Range) As ReDimUI
    Dim grid() As Variant
    Dim rowNo As Long
    Dim colNo As Long

    RequireKind KIND_TABLE, "ExportTo"
    If mTableCols = 0 Then
        Set ExportTo = Me
        Exit Function
    End If
    EnsureTableShown
    ReDim grid(1 To mTableShownCount + 1, 1 To mTableCols)
    For colNo = 1 To mTableCols
        grid(1, colNo) = LiteralCell(mTableHeads(colNo))
        For rowNo = 1 To mTableShownCount
            grid(rowNo + 1, colNo) = LiteralCell(mTableCells(colNo, mTableShown(rowNo)))
        Next rowNo
    Next colNo
    exportAnchor.Cells(1, 1).Resize(mTableShownCount + 1, mTableCols).Value = grid
    Set ExportTo = Me
End Function

' A cell value as a sheet write keeps it: text behind the apostrophe
' Excel hides, so "00123" stays text and "=A1" stays words rather than
' turning into a number or a live formula; other values as they are.
Private Function LiteralCell(ByVal entryValue As Variant) As Variant
    If VarType(entryValue) = vbString Then
        If LenB(entryValue) > 0 Then
            LiteralCell = "'" & entryValue
        Else
            LiteralCell = entryValue
        End If
    Else
        LiteralCell = entryValue
    End If
End Function

' The rows the table shows under its filter, in order.
Public Property Get ShownRowCount() As Long
    RequireKind KIND_TABLE, "ShownRowCount"
    EnsureTableShown
    ShownRowCount = mTableShownCount
End Property

Public Property Get RowCount() As Long
    RequireKind KIND_TABLE, "RowCount"
    RowCount = mTableRows
End Property

' A cell's value by its row as the rows came in, whatever the sort.
Public Property Get CellValue(ByVal rowNumber As Long, ByVal columnNumber As Long) As Variant
    RequireKind KIND_TABLE, "CellValue"
    If rowNumber < 1 Or rowNumber > mTableRows _
        Or columnNumber < 1 Or columnNumber > mTableCols Then
        RaiseError ERROR_INVALID_ARGUMENT, "CellValue", "No such cell."
    End If
    CellValue = mTableCells(columnNumber, rowNumber)
End Property

' The column the rows are sorted by, 0 for the order they came in.
Public Property Get SortColumn() As Long
    RequireKind KIND_TABLE, "SortColumn"
    SortColumn = mSortColumn
End Property

Public Property Get SortedDescending() As Boolean
    RequireKind KIND_TABLE, "SortedDescending"
    SortedDescending = mSortDescending
End Property

' A float TextInput or ComboBox shows this hint in muted ink while it is
' empty, focused or not.
Public Function Placeholder(ByVal hintText As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Placeholder"
    ' A SelectBox and a DatePicker show their Text while nothing is
    ' picked, so their placeholder is that text.
    If (mKind = KIND_SELECT And Not mIsMenu) Or mKind = KIND_DATE Then
        mText = hintText
    ElseIf mKind <> KIND_INPUT And mKind <> KIND_COMBO Then
        RaiseError ERROR_INVALID_OPERATION, "Placeholder", _
            "Placeholder applies to a TextInput, ComboBox, SelectBox, or DatePicker."
    End If
    mPlaceholder = hintText
    Touch
    Set Placeholder = Me
End Function

' Runs while the user types in a float field: after each edit, or once
' typing pauses for DebounceMs. ReDimUI.Sender is the field, and its
' InputValue holds the text so far.
Public Function OnInput(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "OnInput"
    RequireFieldKind "OnInput"
    mInputProc = handlerProc
    Set OnInput = Me
End Function

Public Function DebounceMs(ByVal pauseMs As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "DebounceMs"
    RequireFieldKind "DebounceMs"
    If pauseMs < 0 Then pauseMs = 0
    mDebounceMs = pauseMs
    Set DebounceMs = Me
End Function

' A float field writes its WritesTo key as the user types, once typing
' pauses pauseMs, as well as when the text commits: a table filtered by
' the key narrows while the search is typed. Esc writes back the text
' the field returns to. False writes on commit only.
Public Function WritesLive( _
    Optional ByVal liveOn As Boolean = True, _
    Optional ByVal pauseMs As Long = 200 _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "WritesLive"
    RequireFieldKind "WritesLive"
    If pauseMs < 0 Then pauseMs = 0
    mWritesLive = liveOn
    mLiveWriteMs = pauseMs
    If Not liveOn Then mLiveDueMs = 0
    Set WritesLive = Me
End Function

' Digits only, plus one decimal separator (the locale's; . and , both
' type it) and a leading minus, unless turned off. Pasted text keeps
' what fits a number.
Public Function Numeric( _
    Optional ByVal allowDecimal As Boolean = True, _
    Optional ByVal allowNegative As Boolean = True _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "Numeric"
    RequireFieldKind "Numeric"
    mNumeric = True
    mNumericDecimal = allowDecimal
    mNumericNegative = allowNegative
    Set Numeric = Me
End Function

' Caps the text at maxChars: typing and pasting stop there, and a count
' under the field's right edge shows the length against the cap.
Public Function MaxLength(ByVal maxChars As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "MaxLength"
    RequireFieldKind "MaxLength"
    If maxChars < 0 Then maxChars = 0
    mMaxLength = maxChars
    Touch
    Set MaxLength = Me
End Function

' Checks the text on commit with a Public Function that takes the text
' and returns "" when it is valid or a message when it is not. An
' invalid field shows a danger border and the message under it, and
' rechecks on every edit until the text passes. The commit still
' happens; ValidationError reads the message.
Public Function Validates(ByVal checkProc As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Validates"
    RequireFieldKind "Validates"
    mValidateProc = checkProc
    ' A stack keeps a row for the check's message: the draw reserves it.
    Touch
    Set Validates = Me
End Function

Public Property Get ValidationError() As String
    RequireRole ROLE_COMPONENT, "ValidationError"
    ValidationError = mValidationError
End Property

Public Property Get IsVisible() As Boolean
    RequireRole ROLE_COMPONENT, "IsVisible"
    IsVisible = mVisible
End Property

' The alternative text screen readers announce for the control. ReDim
' writes one from the kind, text, and state ("Save, button", "Agree,
' checkbox, checked", ", unavailable" when disabled); AltText replaces
' it, and an empty string restores the generated one.
' An icon from the Windows icon font before the control's text, or alone
' when it has none: a name from ReDimUI.IconNames, such as "Save" or
' "Delete", or one character of IconFont; "" takes it off. An icon
' button without text takes the icon's name for screen readers.
Public Function Icon(ByVal iconName As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Icon"
    If mKind <> KIND_BUTTON And mKind <> KIND_LABEL Then
        RaiseError ERROR_INVALID_OPERATION, "Icon", _
            "Icon applies to Button and Label."
    End If
    If LenB(iconName) = 0 Then
        mIconGlyph = vbNullString
    Else
        mIconGlyph = ReDimUI.IconGlyph(iconName)
    End If
    mIconName = iconName
    Touch
    Set Icon = Me
End Function

' A count or short note in a pill on the control's top-right corner, in
' the danger color, such as the unread count on an Inbox button; ""
' takes it off. A click on it acts as a click on the control.
Public Function BadgeText(ByVal badgeWords As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "BadgeText"
    mBadgeText = badgeWords
    Touch
    Set BadgeText = Me
End Function

' Puts the control in a stack, after the members already there. The
' stack places it from then on, so its own position no longer counts;
' its size still does. InStack "" takes it out where it stands.
Public Function InStack(ByVal stackId As String) As ReDimUI
    Dim hostApp As ReDimUI
    Dim stackValue As ReDimUI

    RequireRole ROLE_COMPONENT, "InStack"
    Set InStack = Me
    If StrComp(stackId, mStackId, vbTextCompare) = 0 Then Exit Function
    Set hostApp = OwnerApp
    If LenB(stackId) > 0 Then
        If Not hostApp.TryGetComponent(stackId, stackValue) Then
            RaiseError ERROR_NOT_FOUND, "InStack", _
                "No stack named '" & stackId & "' is in this app; create it first."
        End If
        If stackValue.ComponentKind <> KIND_STACK Then
            RaiseError ERROR_INVALID_ARGUMENT, "InStack", _
                "'" & stackId & "' is not a Stack."
        End If
    End If
    If LenB(mStackId) > 0 Then
        If hostApp.TryGetComponent(mStackId, stackValue) Then
            stackValue.LeaveStack mComponentId
            ' The stack it leaves closes the gap, where it kept the gap
            ' and its old height until something else redrew it.
            hostApp.NotifyComponentTouched mStackId
        End If
    End If
    RestoreOwnWidth
    mStackId = stackId
    mAppliedFlowSig = vbNullString
    If LenB(stackId) > 0 Then
        If hostApp.TryGetComponent(stackId, stackValue) Then
            stackValue.JoinStack mComponentId
        End If
        mAnchor = vbNullString
        mRelMode = REL_NONE
    End If
    Touch
End Function

' Puts the control in an expander's panel: it shows only while the
' expander is open. The same as OnTab expanderId, 1.
Public Function InExpander(ByVal expanderId As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "InExpander"
    Set InExpander = OnTab(expanderId, 1)
End Function

' The points between a stack's members.
Public Function Gap(ByVal gapPoints As Double) As ReDimUI
    RequireKind KIND_STACK, "Gap"
    mStackGap = gapPoints
    MarkStackStale
    Touch
    Set Gap = Me
End Function

' The points between a stack's edges and its members.
Public Function Padding(ByVal paddingPoints As Double) As ReDimUI
    RequireKind KIND_STACK, "Padding"
    mStackPadding = paddingPoints
    MarkStackStale
    Touch
    Set Padding = Me
End Function

' Runs the members left to right instead of top to bottom, their tops
' aligned below the tallest caption among them.
Public Function Across(Optional ByVal acrossOn As Boolean = True) As ReDimUI
    RequireKind KIND_STACK, "Across"
    mStackAcross = acrossOn
    MarkStackStale
    Touch
    Set Across = Me
End Function

' A stack running down gives its members its own width, less padding.
Public Function Stretch(Optional ByVal stretchOn As Boolean = True) As ReDimUI
    RequireKind KIND_STACK, "Stretch"
    mStackStretch = stretchOn
    MarkStackStale
    Touch
    Set Stretch = Me
End Function

' Opens or closes an expander from code: its panel shows or hides, and
' nothing is written or fired.
Public Function Expanded(Optional ByVal expandedOn As Boolean = True) As ReDimUI
    RequireKind KIND_EXPANDER, "Expanded"
    mChecked = expandedOn
    Touch
    Set Expanded = Me
End Function

Public Property Get IsExpanded() As Boolean
    RequireRole ROLE_COMPONENT, "IsExpanded"
    IsExpanded = (mKind = KIND_EXPANDER And mChecked)
End Property

' The palette entries a control offers: a shown, enabled button with a
' click handler offers its text; a menu offers each command as
' "Menu: Command".
Friend Sub OfferPaletteEntries(ByVal hostApp As ReDimUI, ByVal entryTexts As Collection)
    Dim commandWords As Variant

    If Not mVisible Or Not mEnabled Then Exit Sub
    If Left$(mComponentId, 4) = "mdl_" Then Exit Sub
    If mKind = KIND_BUTTON Then
        If LenB(mClickProc) > 0 Or LenB(mAsyncClickProc) > 0 Then
            hostApp.AddPaletteEntry entryTexts, mText, "btn" & vbTab & mComponentId
        End If
    ElseIf mIsMenu And Not mCommandOrder Is Nothing Then
        For Each commandWords In mCommandOrder
            If ItemPickable(ExactItemMatch(CStr(commandWords))) Then
                hostApp.AddPaletteEntry entryTexts, mText & ": " & CStr(commandWords), _
                    "menu" & vbTab & mComponentId & vbTab & CStr(commandWords)
            End If
        Next commandWords
    End If
End Sub

Friend Sub MarkMenu()
    If mIsMenu Then Exit Sub
    mIsMenu = True
    If Not mVariantChosen Then mStyleVariant = VARIANT_SECONDARY
    Touch
End Sub

' A command. On a MenuButton it adds a row to the menu; on an app it adds
' an entry to the command palette. commandWords names it, handlerProc is
' the Public procedure it runs, and iconName an optional icon from
' IconNames. A menu command without a handler runs the menu's OnClick,
' where LastCommand names it.
Public Function AddCommand( _
    ByVal commandWords As String, _
    Optional ByVal handlerProc As String, _
    Optional ByVal iconName As String _
) As ReDimUI
    Dim commandKey As String
    Dim existing As Variant
    Dim glyphText As String

    If mRole <> ROLE_APP Then
        RequireRole ROLE_COMPONENT, "AddCommand"
        If Not mIsMenu Then
            RaiseError ERROR_INVALID_OPERATION, "AddCommand", _
                "AddCommand applies to a MenuButton or an app."
        End If
    End If
    ' An unknown icon raises before anything is recorded, so the same
    ' call with the name fixed runs clean.
    If LenB(iconName) > 0 Then glyphText = ReDimUI.IconGlyph(iconName)
    commandKey = LCase$(commandWords)
    If mCommandProcs Is Nothing Then
        Set mCommandProcs = New Collection
        Set mCommandIcons = New Collection
        Set mCommandOrder = New Collection
    End If
    If TryGetItem(mCommandProcs, commandKey, existing) Then
        mCommandProcs.Remove commandKey
        mCommandIcons.Remove commandKey
    Else
        mCommandOrder.Add commandWords
    End If
    ' A menu's row comes back with its command after RemoveItem took it.
    If mRole <> ROLE_APP Then
        If ExactItemMatch(commandWords) = 0 Then AddItem commandWords
    End If
    mCommandProcs.Add handlerProc, commandKey
    mCommandIcons.Add glyphText, commandKey
    Set AddCommand = Me
End Function

' The text of the command run last, on a MenuButton or an app.
Public Property Get LastCommand() As String
    LastCommand = mLastCommand
End Property

Private Function CommandProcOf(ByVal commandWords As String) As String
    Dim found As Variant

    If mCommandProcs Is Nothing Then Exit Function
    If TryGetItem(mCommandProcs, LCase$(commandWords), found) Then CommandProcOf = CStr(found)
End Function

Private Function CommandGlyphOf(ByVal commandWords As String) As String
    Dim found As Variant

    If mCommandIcons Is Nothing Then Exit Function
    If TryGetItem(mCommandIcons, LCase$(commandWords), found) Then CommandGlyphOf = CStr(found)
End Function

' A menu pick: the menu closes and the command's handler runs, with the
' menu as the sender; a command without one runs the menu's OnClick.
Private Sub RunMenuCommand(ByVal hostApp As ReDimUI, ByVal commandWords As String)
    Dim commandProc As String

    mSelectOpen = False
    mListHighlight = 0
    mLastCommand = commandWords
    Touch
    commandProc = CommandProcOf(commandWords)
    If LenB(commandProc) > 0 Then
        ReDimUI.RunHandlerAs hostApp, Me, commandProc
    Else
        RunClickHandlers hostApp
    End If
End Sub

' The palette runs a menu's command by its text, while the menu takes
' clicks and the command can be picked: an op that made the menu busy,
' or a command disabled since the palette opened, ran anyway.
Friend Sub RunCommandNamed(ByVal hostApp As ReDimUI, ByVal commandWords As String)
    If Not mVisible Or Not mEnabled Or mBusy Then Exit Sub
    If Not ItemPickable(ExactItemMatch(commandWords)) Then Exit Sub
    RunMenuCommand hostApp, commandWords
End Sub

' A menu row's text: its icon in the icon font, then the command in the
' theme's, whatever font the replaced text began with.
Private Sub StyleMenuRow( _
    ByVal rowLetters As Object, _
    ByVal themeValue As ReDimUI, _
    ByVal rowText As String _
)
    rowLetters.Font.Name = themeValue.FontName
    If Left$(rowText, 1) <> vbTab And Mid$(rowText, 2, 1) = vbTab Then
        rowLetters.Characters(1, 1).Font.Name = ReDimUI.IconFont
    End If
End Sub

Public Function AltText(ByVal altDescription As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "AltText"
    mAltText = altDescription
    Touch
    Set AltText = Me
End Function

' A short note that shows once the pointer rests on the control for the
' Windows tooltip delay, and that screen readers read with the control.
Public Function Tooltip(ByVal tipText As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "Tooltip"
    mTooltip = tipText
    If LenB(tipText) > 0 Then OwnerApp.NoteTooltips
    Touch
    Set Tooltip = Me
End Function

' The tooltip while the control is disabled: why it is, and what
' enables it.
Public Function DisabledReason(ByVal reasonText As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "DisabledReason"
    mDisabledReason = reasonText
    If LenB(reasonText) > 0 Then OwnerApp.NoteTooltips
    Touch
    Set DisabledReason = Me
End Function

Public Function Value(ByVal newNumber As Double) As ReDimUI
    RequireRole ROLE_COMPONENT, "Value"
    ' A group header is a label, never a selection.
    If mKind = KIND_SELECT Then
        If IsGroupHeader(CLng(newNumber)) Then newNumber = 0
    End If
    ' A date picker holds a day: a time given with it, as Now brings one,
    ' went on into the calendar's cursor and the days it wrote.
    If mKind = KIND_DATE And newNumber <> 0 Then
        If newNumber >= DAY_SERIAL_FIRST And newNumber < DAY_SERIAL_LAST + 1 Then
            newNumber = CDbl(DayOnly(CDate(newNumber)))
        End If
    End If
    mValue = newNumber
    If mValidationLive Then RecheckPick OwnerApp
    Touch
    Set Value = Me
End Function

Public Property Get CurrentValue() As Double
    RequireRole ROLE_COMPONENT, "CurrentValue"
    If mKind = KIND_TABS Then
        CurrentValue = ShownTab()
    Else
        CurrentValue = mValue
    End If
End Property

Public Property Get CurrentText() As String
    RequireRole ROLE_COMPONENT, "CurrentText"
    CurrentText = ResolveText()
End Property

' The selected item's text on a SelectBox, ComboBox, RadioGroup, or Tabs,
' and "" while nothing is selected: never a placeholder, and a combo's
' free text only when it names an item.
Public Property Get SelectedText() As String
    Dim selectedAt As Long

    RequireRole ROLE_COMPONENT, "SelectedText"
    selectedAt = SelectedPosition("SelectedText")
    If selectedAt >= 1 Then SelectedText = ItemAt(selectedAt)
End Property

' The selected item's value (see ItemValueAt), or Empty while nothing is
' selected.
Public Property Get SelectedValue() As Variant
    Dim selectedAt As Long
    Dim stateValue As Variant

    RequireRole ROLE_COMPONENT, "SelectedValue"
    selectedAt = SelectedPosition("SelectedValue")
    If selectedAt < 1 Then Exit Property
    AssignVariant stateValue, ItemStateValue(ItemAt(selectedAt))
    If IsObject(stateValue) Then
        Set SelectedValue = stateValue
    Else
        SelectedValue = stateValue
    End If
End Property

' The selected item's position for the selection readers, 0 for none.
Private Function SelectedPosition(ByVal memberName As String) As Long
    Select Case mKind
        Case KIND_SELECT, KIND_RADIO
            If mIsMenu Then GoTo NotSelectable
            SelectedPosition = CLng(mValue)
        Case KIND_TABS
            SelectedPosition = ShownTab()
        Case KIND_COMBO
            SelectedPosition = ExactItemMatch(FieldTextNow(OwnerApp.Sheet))
        Case Else
            GoTo NotSelectable
    End Select
    If SelectedPosition < 1 Or SelectedPosition > ItemCount Then SelectedPosition = 0
    Exit Function
NotSelectable:
    RaiseError ERROR_INVALID_OPERATION, memberName, _
        memberName & " applies to a SelectBox, ComboBox, RadioGroup, or Tabs."
End Function

Public Property Get IsEnabled() As Boolean
    RequireRole ROLE_COMPONENT, "IsEnabled"
    IsEnabled = mEnabled
End Property

Public Property Get IsBusy() As Boolean
    RequireRole ROLE_COMPONENT, "IsBusy"
    IsBusy = mBusy
End Property

' Registers a zero-argument workbook procedure run on click.
Public Function OnClick(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "OnClick"
    mClickProc = handlerProc
    Touch
    Set OnClick = Me
End Function

' Registers a zero-argument workbook procedure run through the async engine:
' the button disables itself and shows busy text while the work runs.
Public Function OnClickAsync(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "OnClickAsync"
    mAsyncClickProc = handlerProc
    Touch
    Set OnClickAsync = Me
End Function

' One-declaration navigation link: clicking this component navigates to
' the named window after any OnClick handler runs.
Public Function NavigatesTo(ByVal targetAppId As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "NavigatesTo"
    mNavTargetId = targetAppId
    Touch
    Set NavigatesTo = Me
End Function

Public Function BindText( _
    ByVal stateKey As String, _
    Optional ByVal formatTemplate As String _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "BindText"
    mBindTextKey = stateKey
    mBindTextFormat = formatTemplate
    Touch
    Set BindText = Me
End Function

Public Function BindValue(ByVal stateKey As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "BindValue"
    mBindValueKey = stateKey
    Touch
    Set BindValue = Me
End Function

' invert:=True shows the component while the key is False. The disable-
' while-busy pattern binds Enabled to a running flag with invert.
Public Function BindVisible( _
    ByVal stateKey As String, _
    Optional ByVal invert As Boolean = False _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "BindVisible"
    mBindVisibleKey = stateKey
    mBindVisibleInvert = invert
    Touch
    Set BindVisible = Me
End Function

Public Function BindEnabled( _
    ByVal stateKey As String, _
    Optional ByVal invert As Boolean = False _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "BindEnabled"
    mBindEnabledKey = stateKey
    mBindEnabledInvert = invert
    Touch
    Set BindEnabled = Me
End Function

' Attaches a value to a control, op, or job; a handler reads it from
' ReDimUI.Sender.TagValue, so three feeds can share one Start button
' handler.
Public Function Tag(ByVal attachedValue As Variant) As ReDimUI
    RequireTaggable "Tag"
    AssignVariant mTag, attachedValue
    Set Tag = Me
End Function

Public Property Get TagValue() As Variant
    RequireTaggable "TagValue"
    If IsObject(mTag) Then
        Set TagValue = mTag
    Else
        TagValue = mTag
    End If
End Property

Private Sub RequireTaggable(ByVal memberName As String)
    If mRole = ROLE_COMPONENT Or mRole = ROLE_ASYNC_OP Or mRole = ROLE_JOB Then Exit Sub
    RaiseError ERROR_INVALID_OPERATION, memberName, _
        memberName & " applies to a component, an async op, or a job; this value is " & _
        RoleWords(mRole) & "."
End Sub

Public Function WritesTo(ByVal stateKey As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "WritesTo"
    If StrComp(mWritesToKey, stateKey, vbTextCompare) <> 0 Then mFollowPending = True
    mWritesToKey = stateKey
    Set WritesTo = Me
End Function

Public Function Checked(ByVal flag As Boolean) As ReDimUI
    RequireRole ROLE_COMPONENT, "Checked"
    mChecked = flag
    Touch
    Set Checked = Me
End Function

Public Property Get IsChecked() As Boolean
    RequireRole ROLE_COMPONENT, "IsChecked"
    IsChecked = mChecked
End Property

Public Function Items(ParamArray listItems() As Variant) As ReDimUI
    Dim itemList As Variant

    RequireRole ROLE_COMPONENT, "Items"
    itemList = listItems
    Set Items = ItemsFrom(itemList)
End Function

' Replaces the item list from a 1D array, a Collection, a Range (one
' item per non-empty cell), or a ROneCOne sequence, so pickers can be
' fed straight from data. A value source of the same shape pairs each
' item with the value WritesTo writes for it.
Public Function ItemsFrom( _
    ByVal itemSource As Variant, _
    Optional ByVal valueSource As Variant _
) As ReDimUI
    Dim keptChecks As Collection
    Dim keptPick As String

    RequireRole ROLE_COMPONENT, "ItemsFrom"
    ' A check list keeps its checks on the items the new list still has,
    ' by text, so a rebuild with the same items keeps what the user
    ' checked; a pick stays on its item the same way, where it stayed on
    ' the position whatever item came to fill it.
    If Not mCheckedSet Is Nothing Then Set keptChecks = CheckedTexts()
    If HoldsItemPick() Then keptPick = ItemAt(CLng(mValue))
    Set mItems = ReadItemSource(itemSource, "ItemsFrom")
    ForgetOldItems
    If Not IsMissing(valueSource) Then
        PairItemValues itemSource, valueSource, "ItemsFrom"
    End If
    ItemsChanged
    If LenB(keptPick) > 0 Then mValue = ExactItemMatch(keptPick)
    ClampItemSelection
    If Not keptChecks Is Nothing Then CheckItemTexts keptChecks
    Touch
    Set ItemsFrom = Me
End Function

' What an item list replaced whole lets go of: the values (a transfer
' list's chosen items keep theirs), the disabled items and group headers,
' and the available side's selection and an open list's highlight, which
' named rows of the old list.
Private Sub ForgetOldItems()
    ResetItemValues
    ForgetItemMarks
    If Not mPanelSel(0) Is Nothing Then Set mPanelSel(0) = New Collection
    mListHighlight = 0
End Sub

' True for a kind whose value is the number of the item picked.
Private Function HoldsItemPick() As Boolean
    Select Case mKind
        Case KIND_SELECT, KIND_COMBO, KIND_RADIO, KIND_TABS
            HoldsItemPick = Not mIsMenu
    End Select
End Function

' Fills the transfer list's chosen (right-hand) side from a 1D array, a
' Collection, a Range, or a ROneCOne sequence, mirroring ItemsFrom for
' the available side, values included.
Public Function ChosenFrom( _
    ByVal itemSource As Variant, _
    Optional ByVal valueSource As Variant _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "ChosenFrom"
    Set mChosenItems = ReadItemSource(itemSource, "ChosenFrom")
    ItemsChanged
    If Not IsMissing(valueSource) Then
        PairItemValues itemSource, valueSource, "ChosenFrom"
    End If
    Set mPanelSel(1) = New Collection
    Touch
    Set ChosenFrom = Me
End Function

' Seeds the checkbox list's checked rows by item text; names that match
' no item are ignored. Programmatic, so no state write and no OnChange.
Public Function CheckedFrom(ByVal itemSource As Variant) As ReDimUI
    RequireRole ROLE_COMPONENT, "CheckedFrom"
    CheckItemTexts ReadItemSource(itemSource, "CheckedFrom")
    Touch
    Set CheckedFrom = Me
End Function

' Checks exactly the items whose texts are wanted, ignoring case.
Private Sub CheckItemTexts(ByVal wantedTexts As Collection)
    Dim entry As Variant
    Dim idx As Long
    Dim wantedSet As Collection
    Dim ignored As Variant

    ' Wanted texts go into a keyed set (Collection keys compare without
    ' case, like the match this replaced), so each item costs one lookup
    ' instead of a scan of the wanted list.
    Set wantedSet = New Collection
    For Each entry In wantedTexts
        On Error Resume Next
        wantedSet.Add True, CStr(entry)
        Err.Clear
        On Error GoTo 0
    Next entry
    Set mCheckedSet = New Collection
    If Not mItems Is Nothing Then
        EnsureItemTexts
        For idx = 1 To mItems.Count
            If TryGetItem(wantedSet, mItemTexts(idx), ignored) Then
                mCheckedSet.Add idx
            End If
        Next idx
    End If
End Sub

' The texts of the items checked now.
Private Function CheckedTexts() As Collection
    Dim entry As Variant

    Set CheckedTexts = New Collection
    If mCheckedSet Is Nothing Then Exit Function
    For Each entry In mCheckedSet
        If CLng(entry) >= 1 And CLng(entry) <= ItemCount Then
            CheckedTexts.Add ItemAt(CLng(entry))
        End If
    Next entry
End Function

' The numbers a Sparkline plots, in order, from an array, a Collection,
' a Range (row by row), or a ROneCOne sequence; blanks and text are
' left out.
Public Function ValuesFrom(ByVal valueSource As Variant) As ReDimUI
    Dim gathered As Collection
    Dim entry As Variant
    Dim kept As Long

    RequireKind KIND_SPARKLINE, "ValuesFrom"
    ' The entries as they are: a date or a time is a number, as Excel
    ' plots it, where reading each as text first ("6:00:00 AM") left it out.
    Set gathered = ReadRawSource(valueSource, "ValuesFrom")
    Erase mSparkValues
    If gathered.Count > 0 Then
        ReDim mSparkValues(1 To gathered.Count)
        For Each entry In gathered
            If PlotsAsNumber(entry) Then
                kept = kept + 1
                mSparkValues(kept) = CDbl(entry)
            End If
        Next entry
    End If
    mSparkCount = kept
    mSparkVersion = mSparkVersion + 1
    Touch
    Set ValuesFrom = Me
End Function

' Whether a source entry is a sparkline value: a number, a date or time,
' or text that reads as a number; not a blank, a truth value, or an error.
Private Function PlotsAsNumber(ByVal entry As Variant) As Boolean
    ' VarType reads an object's default member, which a ROneCOne raises on.
    If IsObject(entry) Then Exit Function
    Select Case VarType(entry)
        Case vbEmpty, vbNull, vbBoolean, vbError, vbDataObject
        Case vbDate
            PlotsAsNumber = True
        Case Else
            If Not IsArrayValue(entry) Then PlotsAsNumber = IsNumeric(entry)
    End Select
End Function

' Reads an item source into a fresh Collection of strings. Accepts a 1D
' array, a Collection, a Range (one item per non-empty cell) or the 2D
' array its Value gives, or a ROneCOne sequence, as ReadRawSource reads
' them. Null and Empty entries list nothing.
Private Function ReadItemSource( _
    ByVal itemSource As Variant, _
    ByVal memberName As String _
) As Collection
    Dim gathered As Collection
    Dim entry As Variant
    Dim fromRange As Boolean
    Dim entryText As String

    fromRange = (TypeName(itemSource) = "Range")
    If IsArrayValue(itemSource) Then fromRange = IsTwoDimensional(itemSource)
    Set gathered = New Collection
    For Each entry In ReadRawSource(itemSource, memberName)
        If Not IsNull(entry) And Not IsEmpty(entry) Then
            entryText = ValueWords(entry)
            If Not fromRange Or LenB(entryText) > 0 Then gathered.Add entryText
        End If
    Next entry
    Set ReadItemSource = gathered
End Function

' A value's words, an item's or a cell's: an error value as its cell
' shows it, "#N/A" where CStr gave "Error 2042".
Private Function ValueWords(ByVal entry As Variant) As String
    If IsError(entry) Then
        ValueWords = ErrorCellText(entry)
    Else
        ValueWords = CStr(entry)
    End If
End Function

' Adds an array's entries to a collection: a 2D one, as a range's Value
' gives, row by row in the order a range reads.
Private Sub GatherArray(ByVal gathered As Collection, ByVal arrayValue As Variant)
    Dim rowIdx As Long
    Dim colIdx As Long

    ' A dynamic array never sized, as `Dim picks() As String` left empty,
    ' lists nothing, as Array() does, where its bounds raised error 9.
    If Not ArraySized(arrayValue) Then Exit Sub
    If IsTwoDimensional(arrayValue) Then
        For rowIdx = LBound(arrayValue, 1) To UBound(arrayValue, 1)
            For colIdx = LBound(arrayValue, 2) To UBound(arrayValue, 2)
                gathered.Add arrayValue(rowIdx, colIdx)
            Next colIdx
        Next rowIdx
    Else
        For rowIdx = LBound(arrayValue) To UBound(arrayValue)
            gathered.Add arrayValue(rowIdx)
        Next rowIdx
    End If
End Sub

' Whether a dynamic array has been sized; asking one that has not for its
' bounds raises.
Private Function ArraySized(ByVal arrayValue As Variant) As Boolean
    On Error GoTo NotSized
    ArraySized = (UBound(arrayValue) >= LBound(arrayValue) - 1)
    Exit Function
NotSized:
End Function

' Whether an array has a second dimension; asking a 1D array for its
' second bounds raises.
Private Function IsTwoDimensional(ByVal arrayValue As Variant) As Boolean
    On Error GoTo OneDimension
    IsTwoDimensional = (UBound(arrayValue, 2) >= LBound(arrayValue, 2))
    Exit Function
OneDimension:
End Function

' The one guarded home for the array test. An object is never an array,
' and asking IsArray about a ROneCOne dereferences its default member,
' which raises on the zero arguments the dereference supplies; the raise
' is then swallowed by any active On Error, leaving Err dirty for the
' next reader. The IsObject short-circuit keeps the object out of IsArray.
Private Function IsArrayValue(ByVal candidate As Variant) As Boolean
    If IsObject(candidate) Then Exit Function
    IsArrayValue = IsArray(candidate)
End Function

' Renders or hides the select-all header row (on by default).
Public Function WithSelectAll( _
    Optional ByVal selectAllOn As Boolean = True _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "WithSelectAll"
    mSelectAllRow = selectAllOn
    Touch
    Set WithSelectAll = Me
End Function

' Programmatic check state for one row: renders, but writes no state and
' fires no OnChange, like every programmatic item mutation.
Public Function SetItemChecked( _
    ByVal itemNumber As Long, _
    ByVal checkedFlag As Boolean _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "SetItemChecked"
    EnsureCheckedSet
    If itemNumber >= 1 And itemNumber <= ItemCount Then
        SetInSet mCheckedSet, itemNumber, checkedFlag
        Touch
    End If
    Set SetItemChecked = Me
End Function

Public Property Get IsItemChecked(ByVal itemNumber As Long) As Boolean
    RequireRole ROLE_COMPONENT, "IsItemChecked"
    If mCheckedSet Is Nothing Then Exit Property
    IsItemChecked = IndexSetHas(mCheckedSet, itemNumber)
End Property

Public Property Get CheckedCount() As Long
    RequireRole ROLE_COMPONENT, "CheckedCount"
    If Not mCheckedSet Is Nothing Then CheckedCount = mCheckedSet.Count
End Property

' Header captions for the transfer list panels; each header also shows the
' live item count.
Public Function Captions( _
    ByVal leftText As String, _
    ByVal rightText As String _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "Captions"
    mPanelCaption(0) = leftText
    mPanelCaption(1) = rightText
    Touch
    Set Captions = Me
End Function

' Up and down arrows in the chosen panel's header move the chosen side's
' selected rows one place, as Alt+Up and Alt+Down do from its rows. The
' chosen order is part of the value, so a move writes WritesTo and
' fires OnChange.
Public Function Reorderable(Optional ByVal reorderOn As Boolean = True) As ReDimUI
    RequireKind KIND_TRANSFER, "Reorderable"
    mReorderable = reorderOn
    Touch
    Set Reorderable = Me
End Function

Public Property Get ChosenCount() As Long
    RequireRole ROLE_COMPONENT, "ChosenCount"
    If Not mChosenItems Is Nothing Then ChosenCount = mChosenItems.Count
End Property

Public Property Get ChosenTextAt(ByVal itemNumber As Long) As String
    RequireRole ROLE_COMPONENT, "ChosenTextAt"
    If mChosenItems Is Nothing Then Exit Property
    If itemNumber < 1 Or itemNumber > mChosenItems.Count Then Exit Property
    ChosenTextAt = CStr(mChosenItems.Item(itemNumber))
End Property

' Appends, or inserts at a 1-based position. The selected item stays
' selected, and checked rows stay checked: an insert at or before them
' shifts their indices along with them. itemValue is what WritesTo
' writes when the item is picked; without one it writes the text.
Public Function AddItem( _
    ByVal itemText As String, _
    Optional ByVal atPosition As Long = 0, _
    Optional ByVal itemValue As Variant _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "AddItem"
    If mItems Is Nothing Then Set mItems = New Collection
    If Not IsMissing(itemValue) Then StoreItemValue itemText, itemValue
    If atPosition >= 1 And atPosition <= mItems.Count Then
        mItems.Add itemText, Before:=atPosition
        If CLng(mValue) >= atPosition Then mValue = mValue + 1
        ShiftItemMarks atPosition, 1
    Else
        mItems.Add itemText
    End If
    ItemsChanged
    Touch
    Set AddItem = Me
End Function

' What names items by number follows them through an insert (a step of
' 1) or a removal (-1) at a position: the checked rows, disabled items,
' and group headers, the available side's selection, the key cursor on
' it, and an open list's highlight. A highlight over a list of matches,
' whose rows an item change reorders, goes, as does one whose item went.
Private Sub ShiftItemMarks(ByVal atPosition As Long, ByVal stepSize As Long)
    Dim listMarks As Variant

    If mKind = KIND_TABS Then
        ' The controls on a tab's panel keep their tab as tabs come and go
        ' before it, and a removed tab's stay hidden: numbered as they
        ' were, they showed under the tab that took their number.
        OwnerApp.ShiftTabMembers mComponentId, atPosition, stepSize
        mAppliedPanelTab = -1
    End If

    For Each listMarks In Array(mCheckedSet, mDisabledItems, mGroupHeaders, mPanelSel(0))
        If stepSize > 0 Then
            ShiftIndexesForInsert listMarks, atPosition
        Else
            ShiftIndexesForRemove listMarks, atPosition
        End If
    Next listMarks
    If mKeyPanel = 0 Then
        If mKeyRow > atPosition Or (mKeyRow = atPosition And stepSize > 0) Then
            mKeyRow = mKeyRow + stepSize
        End If
    End If
    If mListHighlight < 1 Then Exit Sub
    If mKind = KIND_COMBO Or LenB(mSelectFilter) > 0 Then
        mListHighlight = 0
    ElseIf mListHighlight = atPosition And stepSize < 0 Then
        mListHighlight = 0
    ElseIf mListHighlight >= atPosition Then
        mListHighlight = mListHighlight + stepSize
    End If
End Sub

' A set of item numbers follows its items through an insert or a removal.
Private Sub ShiftIndexesForInsert(ByVal indexSet As Collection, ByVal atPosition As Long)
    Dim idx As Long

    If indexSet Is Nothing Then Exit Sub
    For idx = 1 To indexSet.Count
        If CLng(indexSet.Item(idx)) >= atPosition Then
            indexSet.Add CLng(indexSet.Item(idx)) + 1, _
                Before:=idx
            indexSet.Remove idx + 1
        End If
    Next idx
End Sub

Private Sub ShiftIndexesForRemove(ByVal indexSet As Collection, ByVal removedAt As Long)
    Dim idx As Long

    If indexSet Is Nothing Then Exit Sub
    For idx = indexSet.Count To 1 Step -1
        If CLng(indexSet.Item(idx)) = removedAt Then
            indexSet.Remove idx
        ElseIf CLng(indexSet.Item(idx)) > removedAt Then
            indexSet.Add CLng(indexSet.Item(idx)) - 1, _
                Before:=idx
            indexSet.Remove idx + 1
        End If
    Next idx
End Sub

' Removes by 1-based position, or by first matching text, ignoring case
' as ItemPosition does; a String is always text, so an item named "1"
' goes by its name. Removing an item before the selection shifts the
' index; removing the selected item clears the selection to the
' placeholder rather than guessing a neighbor.
Public Function RemoveItem(ByVal indexOrText As Variant) As ReDimUI
    Dim idx As Long

    RequireRole ROLE_COMPONENT, "RemoveItem"
    If mItems Is Nothing Then
        Set RemoveItem = Me
        Exit Function
    End If
    If VarType(indexOrText) <> vbString And IsNumeric(indexOrText) Then
        idx = CLng(indexOrText)
    Else
        idx = ExactItemMatch(CStr(indexOrText))
    End If
    If idx < 1 Or idx > mItems.Count Then
        Set RemoveItem = Me
        Exit Function
    End If
    ' Read from the collection, not the snapshot: a removal leaves the
    ' snapshot stale, and rebuilding it for one text would walk the list.
    If Not mItemValueMap Is Nothing Then ForgetItemValue CStr(mItems.Item(idx))
    mItems.Remove idx
    ItemsChanged
    If CLng(mValue) = idx Then
        mValue = 0
    ElseIf CLng(mValue) > idx Then
        mValue = mValue - 1
    End If
    ShiftItemMarks idx, -1
    Touch
    Set RemoveItem = Me
End Function

Public Function ClearItems() As ReDimUI
    RequireRole ROLE_COMPONENT, "ClearItems"
    Set mItems = New Collection
    Set mCommandProcs = Nothing
    Set mCommandIcons = Nothing
    Set mCommandOrder = Nothing
    ForgetOldItems
    ItemsChanged
    mValue = 0
    If Not mCheckedSet Is Nothing Then Set mCheckedSet = New Collection
    Touch
    Set ClearItems = Me
End Function

Public Property Get ItemCount() As Long
    RequireRole ROLE_COMPONENT, "ItemCount"
    If Not mItems Is Nothing Then ItemCount = mItems.Count
End Property

' A SelectBox, MenuButton, ComboBox, or RadioGroup item that shows but
' cannot be picked: it reads muted, the keys pass over it, a combo never
' suggests it, and a click on it does nothing. A selection already on it
' stays.
Public Function ItemEnabled(ByVal itemNumber As Long, ByVal enabledFlag As Boolean) As ReDimUI
    RequireRole ROLE_COMPONENT, "ItemEnabled"
    If mKind <> KIND_SELECT And mKind <> KIND_COMBO And mKind <> KIND_RADIO Then
        RaiseError ERROR_INVALID_OPERATION, "ItemEnabled", _
            "ItemEnabled applies to a SelectBox, MenuButton, ComboBox, or RadioGroup."
    End If
    If itemNumber >= 1 And itemNumber <= ItemCount Then
        If mDisabledItems Is Nothing Then Set mDisabledItems = New Collection
        SetInSet mDisabledItems, itemNumber, Not enabledFlag
        Touch
    End If
    Set ItemEnabled = Me
End Function

Public Property Get IsItemEnabled(ByVal itemNumber As Long) As Boolean
    RequireRole ROLE_COMPONENT, "IsItemEnabled"
    IsItemEnabled = ItemPickable(itemNumber)
End Property

' Typing filters a SelectBox's or MenuButton's open list to the items
' that contain the letters, in any case, as a combo's does: the face
' shows the letters, Backspace takes one off, Esc clears them before it
' closes, and the arrows and Enter work among the matches. A letter on a
' closed list opens it, and a click that opens it gives it the keys, so
' typing reaches it. Off by default, where letters jump to an item.
Public Function Filterable(Optional ByVal filterOn As Boolean = True) As ReDimUI
    RequireRole ROLE_COMPONENT, "Filterable"
    If mKind <> KIND_SELECT Then
        RaiseError ERROR_INVALID_OPERATION, "Filterable", _
            "Filterable applies to a SelectBox or MenuButton."
    End If
    mFilterable = filterOn
    Touch
    Set Filterable = Me
End Function

' Appends a group header to a SelectBox: a bold, muted row that labels
' the items after it. It takes a place in the item list, so ItemCount
' counts it and later item numbers count past it, and it cannot be
' picked.
Public Function AddGroup(ByVal groupCaption As String) As ReDimUI
    RequireKind KIND_SELECT, "AddGroup"
    If mItems Is Nothing Then Set mItems = New Collection
    mItems.Add groupCaption
    If mGroupHeaders Is Nothing Then Set mGroupHeaders = New Collection
    mGroupHeaders.Add mItems.Count
    ItemsChanged
    Touch
    Set AddGroup = Me
End Function

' A member of one kind raises on a component of any other, naming the
' kind it belongs to.
Private Sub RequireKind(ByVal kindCode As Long, ByVal memberName As String)
    RequireRole ROLE_COMPONENT, memberName
    If mKind <> kindCode Then
        RaiseError ERROR_INVALID_OPERATION, memberName, _
            memberName & " applies to " & KindName(kindCode) & " only."
    End If
End Sub

' A text field's builders raise on other kinds rather than do nothing.
Private Sub RequireFieldKind(ByVal memberName As String)
    If mKind <> KIND_INPUT And mKind <> KIND_COMBO Then
        RaiseError ERROR_INVALID_OPERATION, memberName, _
            memberName & " applies to a TextInput or ComboBox."
    End If
End Sub

' A SelectBox (not a MenuButton), DatePicker, or RadioGroup: a control
' whose value is a pick, which Required and ErrorText speak for under it.
Private Function IsPickKind() As Boolean
    IsPickKind = (mKind = KIND_SELECT And Not mIsMenu) Or mKind = KIND_DATE _
        Or mKind = KIND_RADIO
End Function

Private Sub ForgetItemMarks()
    Set mDisabledItems = Nothing
    Set mGroupHeaders = Nothing
End Sub

' True for an item that can be picked: in the list, and neither a
' disabled item nor a group header.
Private Function ItemPickable(ByVal itemNumber As Long) As Boolean
    If itemNumber < 1 Or itemNumber > ItemCount Then Exit Function
    If Not mDisabledItems Is Nothing Then
        If IndexSetHas(mDisabledItems, itemNumber) Then Exit Function
    End If
    If Not mGroupHeaders Is Nothing Then
        If IndexSetHas(mGroupHeaders, itemNumber) Then Exit Function
    End If
    ItemPickable = True
End Function

' The disabled item numbers, for draw keys that must follow ItemEnabled.
Private Function DisabledItemsSig() As String
    Dim entry As Variant

    If mDisabledItems Is Nothing Then Exit Function
    For Each entry In mDisabledItems
        DisabledItemsSig = DisabledItemsSig & "~" & CStr(entry)
    Next entry
End Function

Private Function IsGroupHeader(ByVal itemNumber As Long) As Boolean
    If mGroupHeaders Is Nothing Then Exit Function
    IsGroupHeader = IndexSetHas(mGroupHeaders, itemNumber)
End Function

' The pickable row nearest a target in one direction, else in the
' other; 0 when no row can be picked. The rows are the list's items, or
' with matchList the matches a filter leaves, each naming its item.
Private Function PickableNear( _
    ByVal aimRow As Long, _
    ByVal stepDirection As Long, _
    Optional ByVal matchList As Collection _
) As Long
    Dim rowTotal As Long
    Dim probe As Long

    If matchList Is Nothing Then
        rowTotal = ItemCount
    Else
        rowTotal = matchList.Count
    End If
    If rowTotal = 0 Then Exit Function
    If aimRow < 1 Then aimRow = 1
    If aimRow > rowTotal Then aimRow = rowTotal
    If stepDirection = 0 Then stepDirection = 1
    For probe = aimRow To IIf(stepDirection > 0, rowTotal, 1) Step stepDirection
        If RowPickable(probe, matchList) Then
            PickableNear = probe
            Exit Function
        End If
    Next probe
    For probe = aimRow To IIf(stepDirection > 0, 1, rowTotal) Step -stepDirection
        If RowPickable(probe, matchList) Then
            PickableNear = probe
            Exit Function
        End If
    Next probe
End Function

Private Function RowPickable(ByVal rowNumber As Long, ByVal matchList As Collection) As Boolean
    If matchList Is Nothing Then
        RowPickable = ItemPickable(rowNumber)
    Else
        RowPickable = ItemPickable(CLng(matchList.Item(rowNumber)))
    End If
End Function

Public Property Get ItemTextAt(ByVal itemNumber As Long) As String
    RequireRole ROLE_COMPONENT, "ItemTextAt"
    ItemTextAt = ItemAt(itemNumber)
End Property

' The position of the first item with this text, ignoring case, or 0
' when there is none: a TransferList's available side, or any list's
' items.
Public Property Get ItemPosition(ByVal itemText As String) As Long
    RequireRole ROLE_COMPONENT, "ItemPosition"
    ItemPosition = ExactItemMatch(itemText)
End Property

' The position of a TransferList's chosen item with this text, ignoring
' case, or 0 when it is not chosen.
Public Property Get ChosenPosition(ByVal itemText As String) As Long
    Dim chosenText As Variant
    Dim chosenAt As Long

    RequireRole ROLE_COMPONENT, "ChosenPosition"
    If mChosenItems Is Nothing Then Exit Property
    For Each chosenText In mChosenItems
        chosenAt = chosenAt + 1
        If StrComp(CStr(chosenText), itemText, vbTextCompare) = 0 Then
            ChosenPosition = chosenAt
            Exit Property
        End If
    Next chosenText
End Property

' The item's value, or its text when it has none.
Public Property Get ItemValueAt(ByVal itemNumber As Long) As Variant
    Dim stateValue As Variant

    RequireRole ROLE_COMPONENT, "ItemValueAt"
    AssignVariant stateValue, ItemStateValue(ItemAt(itemNumber))
    If IsObject(stateValue) Then
        Set ItemValueAt = stateValue
    Else
        ItemValueAt = stateValue
    End If
End Property

' A transfer list's chosen item's value, or its text when it has none.
Public Property Get ChosenValueAt(ByVal itemNumber As Long) As Variant
    Dim stateValue As Variant

    RequireRole ROLE_COMPONENT, "ChosenValueAt"
    If mChosenItems Is Nothing Then Exit Property
    If itemNumber < 1 Or itemNumber > mChosenItems.Count Then Exit Property
    AssignVariant stateValue, ItemStateValue(CStr(mChosenItems.Item(itemNumber)))
    If IsObject(stateValue) Then
        Set ChosenValueAt = stateValue
    Else
        ChosenValueAt = stateValue
    End If
End Property

' What WritesTo writes for an item text: its value when it has one,
' else the text.
Private Function ItemStateValue(ByVal itemText As String) As Variant
    Dim found As Variant

    If Not mItemValueMap Is Nothing And LenB(itemText) > 0 Then
        If TryGetItem(mItemValueMap, itemText, found) Then
            If IsObject(found) Then
                Set ItemStateValue = found
            Else
                ItemStateValue = found
            End If
            Exit Function
        End If
    End If
    ItemStateValue = itemText
End Function

' An item's value as text, for the joined WritesTo of multi-pick lists;
' a value that has no text form writes the item's text.
Private Function ItemStateText(ByVal itemText As String) As String
    Dim stateValue As Variant

    If mItemValueMap Is Nothing Then
        ItemStateText = itemText
        Exit Function
    End If
    AssignVariant stateValue, ItemStateValue(itemText)
    ItemStateText = itemText
    If IsObject(stateValue) Or IsNull(stateValue) Then Exit Function
    On Error Resume Next
    ItemStateText = CStr(stateValue)
    On Error GoTo 0
End Function

' An item's value; Empty, as a blank cell in a paired value range gives,
' is no value, so the item writes its text as one given none does.
Private Sub StoreItemValue(ByVal itemText As String, ByVal itemValue As Variant)
    If LenB(itemText) = 0 Then Exit Sub
    ForgetItemValue itemText
    If IsEmpty(itemValue) Then Exit Sub
    If mItemValueMap Is Nothing Then Set mItemValueMap = New Collection
    mItemValueMap.Add itemValue, itemText
End Sub

Private Sub ForgetItemValue(ByVal itemText As String)
    If mItemValueMap Is Nothing Or LenB(itemText) = 0 Then Exit Sub
    On Error Resume Next
    mItemValueMap.Remove itemText
    On Error GoTo 0
End Sub

' A replaced item list drops its values, except those of a transfer
' list's chosen items, which the replacement leaves in place.
Private Sub ResetItemValues()
    Dim keptMap As Collection
    Dim entry As Variant
    Dim found As Variant

    If mItemValueMap Is Nothing Then Exit Sub
    If Not mChosenItems Is Nothing Then
        For Each entry In mChosenItems
            If TryGetItem(mItemValueMap, CStr(entry), found) Then
                If keptMap Is Nothing Then Set keptMap = New Collection
                On Error Resume Next
                keptMap.Add found, CStr(entry)
                On Error GoTo 0
            End If
        Next entry
    End If
    Set mItemValueMap = keptMap
End Sub

' Pairs item texts with values position by position, before empty
' entries are skipped, so a range of items with gaps still lines up
' with its range of values.
Private Sub PairItemValues( _
    ByVal itemSource As Variant, _
    ByVal valueSource As Variant, _
    ByVal memberName As String _
)
    Dim rawTexts As Collection
    Dim rawValues As Collection
    Dim pairedValues() As Variant
    Dim entry As Variant
    Dim idx As Long

    Set rawTexts = ReadRawSource(itemSource, memberName)
    Set rawValues = ReadRawSource(valueSource, memberName)
    If rawTexts.Count <> rawValues.Count Then
        RaiseError ERROR_INVALID_ARGUMENT, memberName, memberName & _
            " needs as many values as items."
    End If
    If rawTexts.Count = 0 Then Exit Sub
    ' Collection reads by index walk from the start; one pass each.
    ReDim pairedValues(1 To rawValues.Count)
    For Each entry In rawValues
        idx = idx + 1
        AssignVariant pairedValues(idx), entry
    Next entry
    idx = 0
    For Each entry In rawTexts
        idx = idx + 1
        If Not IsObject(entry) And Not IsNull(entry) Then
            StoreItemValue ValueWords(entry), pairedValues(idx)
        End If
    Next entry
End Sub

' Every entry of a source, empty ones included, with its own type:
' ReadItemSource keeps the text of each, and of a range only the cells
' that hold something. The one reader of sources, so the array test lives
' in exactly one guarded place. A Range is read with one Value per area
' instead of one per cell, in the row-major order For Each over the
' cells gives.
Private Function ReadRawSource( _
    ByVal anySource As Variant, _
    ByVal memberName As String _
) As Collection
    Dim gathered As Collection
    Dim entry As Variant
    Dim area As Range

    Set gathered = New Collection
    If TypeName(anySource) = "Range" Then
        For Each area In anySource.Areas
            If area.CountLarge = 1 Then
                gathered.Add area.Value
            Else
                GatherArray gathered, area.Value
            End If
        Next area
    ElseIf TypeName(anySource) = "Collection" Or TypeName(anySource) = "ROneCOne" Then
        For Each entry In anySource
            gathered.Add entry
        Next entry
    ElseIf IsArrayValue(anySource) Then
        GatherArray gathered, anySource
    Else
        RaiseError ERROR_INVALID_ARGUMENT, memberName, memberName & _
            " accepts an array, a Collection, a Range, or a ROneCOne sequence."
    End If
    Set ReadRawSource = gathered
End Function

Private Sub ClampItemSelection()
    If mItems Is Nothing Then
        mValue = 0
    ElseIf CLng(mValue) > mItems.Count Then
        mValue = 0
    End If
End Sub

' Item rows a SelectBox or ComboBox drop list shows at once, eight by
' default. A longer list windows: pager rows at the list edges count
' the items beyond them and page the window when clicked.
Public Function ListRows(ByVal shownRows As Long) As ReDimUI
    RequireRole ROLE_COMPONENT, "ListRows"
    If mKind <> KIND_SELECT And mKind <> KIND_COMBO Then
        RaiseError ERROR_INVALID_OPERATION, "ListRows", _
            "ListRows applies to SelectBox and ComboBox only."
    End If
    If shownRows < 1 Then
        RaiseError ERROR_INVALID_ARGUMENT, "ListRows", _
            "ListRows needs at least one row."
    End If
    mListRows = shownRows
    Touch
    Set ListRows = Me
End Function

Public Function SliderRange( _
    ByVal lowestValue As Long, _
    ByVal highestValue As Long, _
    Optional ByVal stepSize As Long = 1 _
) As ReDimUI
    RequireRole ROLE_COMPONENT, "SliderRange"
    If highestValue <= lowestValue Then
        RaiseError ERROR_INVALID_ARGUMENT, "SliderRange", _
            "maximum must be greater than minimum."
    End If
    ' A step of zero or less would leave a stepper's buttons and arrow
    ' keys dead or reversed.
    If stepSize <= 0 Then
        RaiseError ERROR_INVALID_ARGUMENT, "SliderRange", _
            "step must be greater than zero."
    End If
    mSliderMin = lowestValue
    mSliderMax = highestValue
    mSliderStep = stepSize
    Touch
    Set SliderRange = Me
End Function

' OnChange is OnClick under a truthful name for value controls: form control
' OnAction fires after the value changes.
Public Function OnChange(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_COMPONENT, "OnChange"
    mClickProc = handlerProc
    Touch
    Set OnChange = Me
End Function

' Reads or writes the backing cell of a TextInput without re-entering the
' SheetChange pipeline.
Public Property Get InputValue() As String
    RequireRole ROLE_COMPONENT, "InputValue"
    If IsFloatField() Then
        InputValue = mText
    Else
        InputValue = ValueWords(InputCell(OwnerApp.Sheet).Value)
    End If
End Property

Public Property Let InputValue(ByVal assignedText As String)
    Dim priorEvents As Boolean
    Dim targetCell As Range
    Dim writeError As Long
    Dim writeDescription As String

    RequireRole ROLE_COMPONENT, "InputValue"
    If IsFloatField() Then
        ' The key takes the text as the field holds it.
        mText = HeldFieldText(assignedText)
        assignedText = mText
        ' A combo's item follows its text, which its open list marks.
        If mKind = KIND_COMBO Then mValue = ExactItemMatch(mText)
        Touch
    Else
        ' The cell is found before events go off, and events come back
        ' even when the write fails (a protected or deleted sheet), since
        ' Excel keeps them off for the whole session otherwise.
        Set targetCell = InputCell(OwnerApp.Sheet)
        priorEvents = Application.EnableEvents
        Application.EnableEvents = False
        On Error Resume Next
        WriteCellWords targetCell, assignedText
        writeError = Err.Number
        writeDescription = Err.Description
        On Error GoTo 0
        Application.EnableEvents = priorEvents
        If writeError <> 0 Then
            RaiseError writeError, "InputValue", writeDescription
        End If
    End If
    WriteFieldKey OwnerApp, assignedText
End Property

' Writes a field's text to its cell as that text. A plain number goes in
' as the number, for formulas and the cell's own number format; any other
' text goes in as text, behind the apostrophe Excel hides, where Excel's
' reading of it turned "02134" into 2134, "1/2" into a date, and "=x"
' into a live formula.
Private Sub WriteCellWords(ByVal cell As Range, ByVal cellWords As String)
    If LenB(cellWords) = 0 Then
        cell.Value = cellWords
    ElseIf PlainNumberWords(cellWords) Then
        cell.Value = CDbl(cellWords)
    Else
        cell.Value = "'" & cellWords
    End If
End Sub

' Whether text is a number spelled as VBA spells it back: "7", "-2",
' "3.5", but not "007", "+7", "1e3", or "1,234".
Private Function PlainNumberWords(ByVal someWords As String) As Boolean
    If Not IsNumeric(someWords) Then Exit Function
    On Error GoTo NotPlain
    PlainNumberWords = (CStr(CDbl(someWords)) = someWords)
NotPlain:
End Function

Friend Function InputCell(ByVal hostSheet As Worksheet) As Range
    If LenB(mAnchor) = 0 Then
        RaiseError ERROR_INVALID_OPERATION, "TextInput", _
            "TextInput '" & mComponentId & "' needs At with a cell anchor."
    End If
    Set InputCell = hostSheet.Range(mAnchor).Cells(1, 1)
End Function

' A cell-backed field's shape sits over its anchor cell and takes the
' click, so a click on the field selects the cell itself. Only the active
' sheet can take a selection; programmatic dispatch elsewhere is a no-op.
Private Sub SelectInputCell(ByVal hostSheet As Worksheet)
    Dim cell As Range

    On Error Resume Next
    Set cell = InputCell(hostSheet)
    If Not cell Is Nothing Then
        If hostSheet Is ActiveSheet Then cell.Select
    End If
    On Error GoTo 0
End Sub

Friend Sub SyncInputFromSheet(ByVal hostApp As ReDimUI, ByVal changed As Range)
    Dim cell As Range
    Dim cellText As String
    Dim exactAt As Long

    If mKind <> KIND_INPUT And mKind <> KIND_COMBO Then Exit Sub
    If LenB(mAnchor) = 0 Then Exit Sub
    ' A hidden field takes no edits, as its locked cell takes none on a
    ' protected surface.
    If Not mVisible Then Exit Sub
    On Error Resume Next
    Set cell = InputCell(hostApp.Sheet)
    On Error GoTo 0
    If cell Is Nothing Then Exit Sub
    If Application.Intersect(cell, changed) Is Nothing Then Exit Sub
    cellText = ValueWords(cell.Value)
    WriteFieldKey hostApp, cellText
    RunChangeHandler hostApp
    ' Combo auto-suggest at commit time, the moment Excel hands control
    ' back: an exact match takes the item and closes; partial matches drop
    ' the list filtered by what was typed; no match stays closed as free
    ' text.
    If mKind = KIND_COMBO Then
        exactAt = ExactItemMatch(cellText)
        If exactAt > 0 Then
            mValue = exactAt
            mSelectOpen = False
        ElseIf LenB(cellText) > 0 _
            And FilterItems(cellText).Count > 0 Then
            mValue = 0
            OpenComboMatches
        Else
            mValue = 0
            mSelectOpen = False
        End If
        Touch
    End If
End Sub

Friend Sub ConfigureToast( _
    ByVal messageText As String, _
    ByVal ttlMs As Long, _
    ByVal slot As Long _
)
    Dim hostApp As ReDimUI
    Dim extentLeft As Double
    Dim extentTop As Double
    Dim extentRight As Double
    Dim viewWidth As Double
    Dim viewHeight As Double

    mText = messageText
    mExpiresAtMs = GetTickCount64() + ttlMs
    mValue = slot
    mToastActionBorder = -1
    Set hostApp = OwnerApp
    ' Tray origin, in preference order: an explicit ToastTray anchor (used
    ' exactly as pinned), or a rail just outside the content's right edge,
    ' clamped into the visible viewport. A toast is a notification first:
    ' when the rail and the viewport disagree, one of them hides the
    ' message, so visibility wins in exactly that case and the rail wins in
    ' every other.
    Dim originLeft As Double
    Dim originTop As Double
    Dim viewLeft As Double
    Dim viewTop As Double
    ' An explicit ToastTray anchor is already a stable pin and always
    ' wins; the sticky rail applies only to the computed, clamped rail.
    If Not hostApp.ToastTrayOrigin(originLeft, originTop) Then
        If Not hostApp.ActiveToastRail(mComponentId, originLeft, originTop) Then
            If hostApp.ContentBounds(extentLeft, extentTop, extentRight) Then
                originLeft = extentRight + 12
                originTop = extentTop
            Else
                hostApp.ResolveViewport extentLeft, extentTop, viewWidth, _
                    viewHeight
                originLeft = extentLeft + viewWidth - mWidth - 12
                originTop = extentTop + 8
            End If
            hostApp.ResolveViewport viewLeft, viewTop, viewWidth, viewHeight
            If originLeft + mWidth + 12 > viewLeft + viewWidth Then
                originLeft = viewLeft + viewWidth - mWidth - 12
            End If
            If originLeft < viewLeft + 12 Then originLeft = viewLeft + 12
            If originTop + mHeight + 8 > viewTop + viewHeight Then
                originTop = viewTop + viewHeight - mHeight - 8
            End If
            If originTop < viewTop + 8 Then originTop = viewTop + 8
        End If
        hostApp.RecordToastRail originLeft, originTop
    End If
    mLeft = originLeft
    mToastOriginTop = originTop
    mTop = originTop + hostApp.ToastStackAbove(mComponentId, slot)
    ' Entrance animation: the shape spawns below its slot and the pump
    ' eases it up into place. During a compaction glide the newcomer's
    ' slot may still be visually occupied by a survivor easing upward, so
    ' the entrance starts below the column as drawn, not just the model:
    ' a gap under the lowest live toast when that is deeper than the
    ' default hop.
    Dim occupiedBottom As Double
    mSlideRemaining = 14
    mToastExiting = False
    mExitRemaining = 0
    occupiedBottom = hostApp.MaxToastVisualBottom(mComponentId)
    If occupiedBottom >= 0 Then
        If occupiedBottom + TOAST_GAP - mTop > mSlideRemaining Then
            mSlideRemaining = occupiedBottom + TOAST_GAP - mTop
        End If
    End If
    If ReDimUI.MotionReduced Then mSlideRemaining = 0
    mVisible = True
End Sub

Friend Property Get ToastSlot() As Long
    If mKind = KIND_TOAST Then ToastSlot = CLng(mValue)
End Property

Friend Property Get ToastVisualTop() As Double
    If mKind = KIND_TOAST Then ToastVisualTop = mTop + mSlideRemaining
End Property

' An expired or dismissed toast fades for a beat instead of popping out
' of existence; removal and compaction follow when the fade completes.
Friend Sub BeginToastExit()
    If mKind <> KIND_TOAST Then Exit Sub
    If mToastExiting Then Exit Sub
    mToastExiting = True
    mExitRemaining = 1
    If ReDimUI.MotionReduced Then mExitRemaining = 0
    ReDimUI.RequestPump
End Sub

Friend Property Get IsToastExitDone() As Boolean
    IsToastExitDone = (mKind = KIND_TOAST And mToastExiting _
        And mExitRemaining <= 0)
End Property

' Moves this toast to a slot stackAbove points under the tray's top,
' easing up from wherever it currently sits (including mid-entrance)
' without a visual jump. A move down, when a toast above grew, lands at
' once, as does every move with motion reduced.
Friend Sub ReslotToast(ByVal newSlot As Long, ByVal stackAbove As Double)
    Dim visualTop As Double
    Dim targetTop As Double

    If mKind <> KIND_TOAST Then Exit Sub
    targetTop = mToastOriginTop + stackAbove
    If newSlot = CLng(mValue) And Abs(targetTop - mTop) < 0.01 Then Exit Sub
    visualTop = mTop + mSlideRemaining
    mValue = newSlot
    mTop = targetTop
    mSlideRemaining = visualTop - mTop
    If mSlideRemaining < 0 Then mSlideRemaining = 0
    If ReDimUI.MotionReduced Or mSlideRemaining = 0 Then
        ' No glide: the next apply moves the shape to its slot, and its
        ' buttons with it.
        mSlideRemaining = 0
        Touch
    End If
    ReDimUI.RequestPump
End Sub

Friend Property Get ToastHeight() As Double
    If mKind = KIND_TOAST Then ToastHeight = mHeight
End Property

' A toast under the pointer holds its countdown before the check.
Friend Function IsExpiredToast(ByVal nowMs As LongLong) As Boolean
    If mKind <> KIND_TOAST Then Exit Function
    HoldToastUnderPointer nowMs
    IsExpiredToast = (nowMs >= mExpiresAtMs)
End Function

' A toast under the pointer stops counting down, and keeps at least a
' second once the pointer leaves, so it can be read and acted on.
Private Sub HoldToastUnderPointer(ByVal nowMs As LongLong)
    Dim pointsX As Double
    Dim pointsY As Double

    If mKind <> KIND_TOAST Or mToastExiting Then Exit Sub
    If Not SheetInFront(OwnerApp) Then
        mToastHeldMs = 0
        Exit Sub
    End If
    ' A card fitted while its sheet was behind another fits to the window
    ' now that the sheet is in front.
    If mToastFitBlind Then
        mToastFitBlind = False
        mAppliedExtrasSig = vbNullString
        Touch
    End If
    If ReDimUI.FramePointer(pointsX, pointsY) Then
        If pointsX >= mLeft And pointsX <= mLeft + mWidth _
            And pointsY >= mTop And pointsY <= mTop + mHeight Then
            If mToastHeldMs = 0 Then
                mToastHeldMs = mExpiresAtMs - nowMs
                If mToastHeldMs < 1000 Then mToastHeldMs = 1000
            End If
            mExpiresAtMs = nowMs + mToastHeldMs
            Exit Sub
        End If
    End If
    mToastHeldMs = 0
End Sub

' Test seam: milliseconds until the toast expires.
Friend Property Get ToastRemainingMs() As Long
    If mKind = KIND_TOAST Then ToastRemainingMs = CLng(mExpiresAtMs - GetTickCount64())
End Property

Friend Property Get IsPendingToast() As Boolean
    IsPendingToast = (mKind = KIND_TOAST)
End Property

' Modal chrome (the reserved mdl_ ids) is viewport-centered and transient,
' so it never counts toward content bounds: a toast fired while a modal is
' up must not shift the tray.
Friend Property Get CountsForBounds() As Boolean
    CountsForBounds = (mKind <> KIND_TOAST And mKind <> KIND_OVERLAY _
        And mVisible And Left$(mComponentId, 4) <> "mdl_")
End Property

Friend Property Get BoundsLeft() As Double
    BoundsLeft = mLeft
End Property

Friend Property Get BoundsTop() As Double
    BoundsTop = mTop
End Property

' A control placed RightOf this one starts past a badge's pill and a
' switch's caption, where it drew over them.
Friend Property Get BoundsRight() As Double
    BoundsRight = mLeft + DrawnSpan()
End Property

Friend Sub MarkCloseModalOnClick()
    mCloseModalOnClick = True
End Sub

Public Sub Remove()
    Dim hostApp As ReDimUI

    RequireRole ROLE_COMPONENT, "Remove"
    Set hostApp = OwnerApp
    If ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then
        ReDimUI.ClearKeyboardFocus
    End If
    DeleteOwnShapes hostApp.Sheet
    ' Controls placed Below or RightOf it stay where they are, rather than
    ' failing every later draw for want of their anchor.
    hostApp.PinPlacedAgainst mComponentId
    If mRelMode <> REL_NONE Then hostApp.ForgetDependent mRelTargetId, mComponentId
    If mKind = KIND_STACK Then hostApp.FreeStackMembers mComponentId
    hostApp.ForgetComponent mComponentId
    ' A key it declared goes back to Excel, unless another control has it.
    If LenB(mShortcut) > 0 Or LenB(mAccessKey) > 0 Then ReDimUI.RefreshAccessKeys
    ' Its panels show again, ungated. A member in a stack queued its
    ' stack's reflow as it showed, which no flush here drains: the stack
    ' kept the member out of its layout until something else drew.
    If mKind = KIND_TABS Or mKind = KIND_EXPANDER Then
        hostApp.ReapplyTabMembers mComponentId, -1
        hostApp.ProcessPendingReflows
    End If
    ' The members after it in its stack close the gap.
    If LenB(mStackId) > 0 Then hostApp.ReflowStackNow mStackId
End Sub

Friend Sub FreeStackMembers(ByVal stackId As String)
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "FreeStackMembers"
    For Each componentValue In mComponents
        componentValue.LeaveGoneStack stackId
    Next componentValue
End Sub

Friend Sub PinPlacedAgainst(ByVal targetComponentId As String)
    Dim componentValue As ReDimUI
    Dim noted As Variant
    Dim dependentId As Variant

    RequireRole ROLE_APP, "PinPlacedAgainst"
    If mPlacedAgainst Is Nothing Then Exit Sub
    If Not TryGetItem(mPlacedAgainst, targetComponentId, noted) Then Exit Sub
    For Each dependentId In noted
        If TryGetComponent(CStr(dependentId), componentValue) Then
            componentValue.PinPlacement mSheet, targetComponentId
        End If
    Next dependentId
    mPlacedAgainst.Remove targetComponentId
End Sub

' A control going away leaves the list of the one it was placed against.
Friend Sub ForgetDependent(ByVal anchorId As String, ByVal dependentId As String)
    Dim noted As Variant
    Dim dependentIds As Collection

    RequireRole ROLE_APP, "ForgetDependent"
    If mPlacedAgainst Is Nothing Then Exit Sub
    If Not TryGetItem(mPlacedAgainst, anchorId, noted) Then Exit Sub
    Set dependentIds = noted
    If TryGetItem(dependentIds, dependentId, noted) Then dependentIds.Remove dependentId
End Sub

' A control placed relative to the one going: its place is worked out
' against it one last time and kept as a fixed position.
Friend Sub PinPlacement(ByVal hostSheet As Worksheet, ByVal goingId As String)
    If mRelMode = REL_NONE Then Exit Sub
    If StrComp(mRelTargetId, goingId, vbTextCompare) <> 0 Then Exit Sub
    On Error Resume Next
    ResolvePlacement hostSheet, OwnerApp
    On Error GoTo 0
    mRelMode = REL_NONE
    mRelTargetId = vbNullString
    Touch
End Sub

Friend Sub ForgetComponent(ByVal targetComponentId As String)
    RequireRole ROLE_APP, "ForgetComponent"
    On Error Resume Next
    mComponents.Remove targetComponentId
    mComponentOrder.Remove targetComponentId
    Err.Clear
    On Error GoTo 0
    mTickablesStale = True
End Sub

' True when a shape of this app's surely does not exist: the sheet held
' none of the app's shapes at mount and the app never drew this one.
' False only means the lookup has to be made.
Friend Function ShapeSurelyAbsent(ByVal drawnName As String) As Boolean
    Dim drawnMark As Variant

    If Not mSurfaceFresh Then Exit Function
    ShapeSurelyAbsent = Not TryGetItem(mDrawnShapes, drawnName, drawnMark)
End Function

' A shape of the app's by name, or Nothing when it is surely absent or the
' sheet does not hold it.
Friend Function DrawnShape(ByVal hostSheet As Worksheet, ByVal drawnName As String) As Shape
    If ShapeSurelyAbsent(drawnName) Then Exit Function
    On Error Resume Next
    Set DrawnShape = hostSheet.Shapes(drawnName)
    On Error GoTo 0
End Function

Friend Sub NoteShapeDrawn(ByVal drawnName As String)
    Dim drawnMark As Variant

    mShapesMade = mShapesMade + 1
    If Not mSurfaceFresh Then Exit Sub
    If TryGetItem(mDrawnShapes, drawnName, drawnMark) Then Exit Sub
    mDrawnShapes.Add drawnName, drawnName
End Sub

' The names of the shapes the app drew for one control, its own and its
' parts'. Nothing on a sheet that held the app's shapes when it mounted,
' whose earlier shapes went unrecorded.
Friend Function DrawnNamesOf(ByVal controlShapeName As String) As Collection
    Dim drawnName As Variant
    Dim partPrefix As String

    If Not mSurfaceFresh Then Exit Function
    Set DrawnNamesOf = New Collection
    partPrefix = controlShapeName & PART_SEPARATOR
    For Each drawnName In mDrawnShapes
        If drawnName = controlShapeName Or Left$(drawnName, Len(partPrefix)) = partPrefix Then
            DrawnNamesOf.Add CStr(drawnName)
        End If
    Next drawnName
End Function

' A shape of this app's that was just deleted is surely absent again.
Friend Sub NoteShapeDropped(ByVal drawnName As String)
    Dim drawnMark As Variant

    If Not mSurfaceFresh Then Exit Sub
    If TryGetItem(mDrawnShapes, drawnName, drawnMark) Then mDrawnShapes.Remove drawnName
End Sub

' Whether any shape on the sheet has a name starting with namePrefix.
Private Function SheetHoldsPrefix(ByVal hostSheet As Worksheet, ByVal namePrefix As String) As Boolean
    Dim candidateShape As Shape
    Dim prefixLength As Long

    prefixLength = Len(namePrefix)
    For Each candidateShape In hostSheet.Shapes
        If StrComp(Left$(candidateShape.Name, prefixLength), namePrefix, vbTextCompare) = 0 Then
            SheetHoldsPrefix = True
            Exit Function
        End If
    Next candidateShape
End Function

' A control started or stopped needing frames: the ticking list is built
' again the next time a frame asks for it.
Friend Sub TickablesChanged()
    mTickablesStale = True
End Sub

Private Function Tickables() As Collection
    Dim componentValue As ReDimUI

    If mTickables Is Nothing Or mTickablesStale Then
        Set mTickables = New Collection
        For Each componentValue In mComponents
            If componentValue.IsTickable Then mTickables.Add componentValue
        Next componentValue
        mTickablesStale = False
    End If
    Set Tickables = mTickables
End Function

' State keys ignore case, as the store's do, so a binding spelled
' "Paused" follows SetState "paused".
Friend Function IsBoundTo(ByVal stateKey As String) As Boolean
    IsBoundTo = SameStateKey(mBindTextKey, stateKey) _
        Or SameStateKey(mBindValueKey, stateKey) _
        Or SameStateKey(mBindVisibleKey, stateKey) _
        Or SameStateKey(mBindEnabledKey, stateKey) _
        Or SameStateKey(mBindSourceKey, stateKey)
    If Not IsBoundTo And SameStateKey(mWritesToKey, stateKey) Then
        IsBoundTo = FollowsWritesTo()
    End If
    If Not IsBoundTo And mKind = KIND_TABLE Then IsBoundTo = FiltersByKey(stateKey)
End Function

' Whether a table's bound filters read the key.
Private Function FiltersByKey(ByVal stateKey As String) As Boolean
    Dim columnFilter As Variant

    If SameStateKey(mFilterByKey, stateKey) Then
        FiltersByKey = True
        Exit Function
    End If
    If mColumnFilters Is Nothing Then Exit Function
    For Each columnFilter In mColumnFilters
        If SameStateKey(CStr(columnFilter(1)), stateKey) Then
            FiltersByKey = True
            Exit Function
        End If
    Next columnFilter
End Function

' A table's bound filters read their keys: the search's words, and each
' column filter's words with the values a list joined into them, none
' while its key is empty or holds the word that lifts it. The rows go
' back to the top when any of it changed, as a typed filter's do.
Private Sub ReadBoundFilters(ByVal hostApp As ReDimUI)
    Dim columnFilter As Variant
    Dim boundWords As String
    Dim filterSig As String

    mBoundSearch = vbNullString
    If LenB(mFilterByKey) > 0 Then mBoundSearch = BoundKeyWords(hostApp, mFilterByKey)
    filterSig = mBoundSearch
    Set mBoundColumns = New Collection
    If Not mColumnFilters Is Nothing Then
        For Each columnFilter In mColumnFilters
            boundWords = BoundKeyWords(hostApp, CStr(columnFilter(1)))
            If LenB(boundWords) > 0 _
                And StrComp(boundWords, CStr(columnFilter(2)), vbTextCompare) <> 0 Then
                mBoundColumns.Add Array(CLng(columnFilter(0)), boundWords, Split(boundWords, ", "))
                filterSig = filterSig & Chr$(2) & CStr(columnFilter(0)) & Chr$(3) & boundWords
            End If
        Next columnFilter
    End If
    If filterSig <> mBoundFilterSig Then
        mBoundFilterSig = filterSig
        mTableOffset = 0
    End If
End Sub

' A key's value as the words a filter reads, "" for a key with none.
Private Function BoundKeyWords(ByVal hostApp As ReDimUI, ByVal stateKey As String) As String
    Dim bound As Variant

    If Not hostApp.HasState(stateKey) Then Exit Function
    AssignVariant bound, hostApp.State(stateKey)
    BoundKeyWords = OneLineWords(StateText(bound))
End Function

Private Function SameStateKey(ByVal boundKey As String, ByVal stateKey As String) As Boolean
    If LenB(boundKey) = 0 Then Exit Function
    SameStateKey = (StrComp(boundKey, stateKey, vbTextCompare) = 0)
End Function

' A key the control follows was written by someone else: the control
' takes the value at its next draw.
Friend Sub NoteStateWritten(ByVal stateKey As String)
    If SameStateKey(mWritesToKey, stateKey) Then mFollowPending = True
End Sub

' The control's own write to its WritesTo key; the redraw it causes
' keeps the control as it is rather than mapping the value back.
Private Sub WriteOwnKey(ByVal hostApp As ReDimUI, ByVal writtenValue As Variant)
    If LenB(mWritesToKey) = 0 Then Exit Sub
    hostApp.WriteStateFrom Me, mWritesToKey, writtenValue
End Sub

' A text field's write to its WritesTo key: a combo writes the value of
' the item its text names, and a text that names no item, as a
' TextInput's text, writes as it is.
Private Sub WriteFieldKey(ByVal hostApp As ReDimUI, ByVal fieldText As String)
    WriteOwnKey hostApp, ItemStateValue(fieldText)
End Sub

' =====================================================================
' Transfer list moves
' =====================================================================

Private Sub EnsureTransferCollections()
    If mItems Is Nothing Then
        Set mItems = New Collection
        ItemsChanged
    End If
    If mChosenItems Is Nothing Then Set mChosenItems = New Collection
    If mPanelSel(0) Is Nothing Then Set mPanelSel(0) = New Collection
    If mPanelSel(1) Is Nothing Then Set mPanelSel(1) = New Collection
End Sub

' True when floating chrome above the canvas claims the point, asked by
' the pump watches before a geometric hit test engages a control that
' the chrome may be covering.
Friend Function PointClaimedByChrome( _
    ByVal pointsX As Double, _
    ByVal pointsY As Double, _
    ByVal exceptComponentId As String _
) As Boolean
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "PointClaimedByChrome"
    For Each componentValue In mComponents
        If componentValue.ComponentId <> exceptComponentId Then
            If componentValue.ChromeClaimsPoint(pointsX, pointsY) Then
                PointClaimedByChrome = True
                Exit Function
            End If
        End If
    Next componentValue
End Function

' The controls Tab visits: positive TabIndex values first, ascending,
' then the rest in creation order. While a modal is up only its buttons
' take part, which keeps focus inside the dialog. With checkedFields the
' same order holds the fields ValidateAll checks instead.
Private Function TabOrder(Optional ByVal checkedFields As Boolean = False) As Collection
    Dim leading As Collection
    Dim trailing As Collection
    Dim orderedId As Variant
    Dim componentValue As ReDimUI
    Dim placed As ReDimUI
    Dim idx As Long
    Dim trapped As Boolean
    Dim inserted As Boolean
    Dim taking As Boolean

    Set leading = New Collection
    Set trailing = New Collection
    trapped = ModalUp()
    For Each orderedId In mComponentOrder
        If TryGetComponent(CStr(orderedId), componentValue) Then
            If checkedFields Then
                taking = componentValue.TakesChecks(Me)
            Else
                taking = componentValue.IsTabStop
                If taking And trapped Then
                    taking = (Left$(componentValue.ComponentId, 4) = "mdl_")
                End If
            End If
            If taking Then
                If componentValue.TabPosition > 0 Then
                    inserted = False
                    For idx = 1 To leading.Count
                        Set placed = leading.Item(idx)
                        If placed.TabPosition > componentValue.TabPosition Then
                            leading.Add componentValue, Before:=idx
                            inserted = True
                            Exit For
                        End If
                    Next idx
                    If Not inserted Then leading.Add componentValue
                Else
                    trailing.Add componentValue
                End If
            End If
        End If
    Next orderedId
    For idx = 1 To trailing.Count
        leading.Add trailing.Item(idx)
    Next idx
    Set TabOrder = leading
End Function

' Moves keyboard focus to the next or previous control in Tab order,
' wrapping, and scrolls it into view. False when no other control can
' take focus, so the caller can simply leave.
Friend Function MoveFocusFrom(ByVal currentId As String, ByVal goingForward As Boolean) As Boolean
    Dim stops As Collection
    Dim idx As Long
    Dim here As Long
    Dim nextStop As ReDimUI

    RequireRole ROLE_APP, "MoveFocusFrom"
    Set stops = TabOrder()
    If stops.Count = 0 Then Exit Function
    For idx = 1 To stops.Count
        Set nextStop = stops.Item(idx)
        If nextStop.ComponentId = currentId Then
            here = idx
        End If
    Next idx
    If here = 0 Then
        idx = IIf(goingForward, 1, stops.Count)
    ElseIf goingForward Then
        idx = here Mod stops.Count + 1
    Else
        idx = (here + stops.Count - 2) Mod stops.Count + 1
    End If
    If idx = here Then Exit Function
    Set nextStop = stops.Item(idx)
    nextStop.TakeFocus Me, False
    nextStop.ScrollIntoSight
    MoveFocusFrom = True
End Function

' Gives keyboard focus to the first control in Tab order.
Public Function FocusFirst() As ReDimUI
    RequireRole ROLE_APP, "FocusFirst"
    MoveFocusFrom vbNullString, True
    Set FocusFirst = Me
End Function

' Checks the app's fields the way a commit does, Required first and
' then Validates: every enabled float field that takes a check and
' shows, or would once the Tabs and Expander panels it sits on show.
' Each that fails shows its message and rechecks as it is edited, and
' the first in Tab order gets focus, its panels shown first. True when
' every field passes.
Public Function ValidateAll() As Boolean
    Dim checkedFields As Collection
    Dim checkedField As ReDimUI
    Dim firstFailed As ReDimUI
    Dim idx As Long

    RequireRole ROLE_APP, "ValidateAll"
    ValidateAll = True
    Set checkedFields = TabOrder(True)
    If checkedFields.Count = 0 Then Exit Function
    BeginUpdate
    For idx = 1 To checkedFields.Count
        Set checkedField = checkedFields.Item(idx)
        If Not checkedField.PassesChecks(Me) Then
            ValidateAll = False
            If firstFailed Is Nothing Then Set firstFailed = checkedField
        End If
    Next idx
    If Not firstFailed Is Nothing Then
        firstFailed.RevealPanels Me
    End If
    EndUpdate
    If Not firstFailed Is Nothing Then
        firstFailed.Focus
    End If
End Function

' The button Enter clicks when focus is on a text field or on a control
' that does not use Enter itself. A modal's OK takes over while it is up.
Public Function DefaultButton(ByVal targetComponentId As String) As ReDimUI
    RequireRole ROLE_APP, "DefaultButton"
    mDefaultButtonId = targetComponentId
    Set DefaultButton = Me
End Function

Friend Sub ClickDefaultButton()
    Dim defaultId As String
    Dim defaultTarget As ReDimUI

    RequireRole ROLE_APP, "ClickDefaultButton"
    If ModalUp() Then
        defaultId = "mdl_ok"
    Else
        defaultId = mDefaultButtonId
    End If
    If LenB(defaultId) = 0 Then Exit Sub
    If Not TryGetComponent(defaultId, defaultTarget) Then Exit Sub
    If Not defaultTarget.IsFocusable Then Exit Sub
    ReDimUI.DispatchShape defaultTarget.ShapeName
End Sub

' The access-key letters this app's controls declare.
Friend Function AccessKeyLetters() As String
    Dim componentValue As ReDimUI
    Dim keyLetter As String

    For Each componentValue In mComponents
        keyLetter = componentValue.AccessKeyLetter
        If LenB(keyLetter) > 0 Then
            If InStr(AccessKeyLetters, keyLetter) = 0 Then
                AccessKeyLetters = AccessKeyLetters & keyLetter
            End If
        End If
    Next componentValue
End Function

' The shortcut codes this app's controls declare, in a Chr$(1)-marked list.
Friend Function ShortcutCodes() As String
    Dim componentValue As ReDimUI
    Dim keyCode As String

    For Each componentValue In mComponents
        keyCode = componentValue.ShortcutCode
        If LenB(keyCode) > 0 Then
            If Not CodeListHas(ShortcutCodes, keyCode) Then
                ShortcutCodes = CodeListAdd(ShortcutCodes, keyCode)
            End If
        End If
    Next componentValue
    If mPaletteOn And LenB(mPaletteKey) > 0 Then
        If Not CodeListHas(ShortcutCodes, mPaletteKey) Then
            ShortcutCodes = CodeListAdd(ShortcutCodes, mPaletteKey)
        End If
    End If
End Function

' Clicks the first control in creation order that declares the key, as
' its shortcut code or its access key letter, and can take a click;
' while a modal is up, only its buttons count.
Friend Function ActivateDeclared(ByVal keyText As String, ByVal byShortcut As Boolean) As Boolean
    Dim orderedId As Variant
    Dim componentValue As ReDimUI
    Dim trapped As Boolean
    Dim declared As Boolean

    RequireRole ROLE_APP, "ActivateDeclared"
    trapped = ModalUp()
    For Each orderedId In mComponentOrder
        If TryGetComponent(CStr(orderedId), componentValue) Then
            ' An access key goes on the controls a shortcut does, a label
            ' or card with a click handler among them, so both ask the same
            ' of the control; asking an access key's control to be
            ' focusable left those deaf to it.
            If byShortcut Then
                declared = (StrComp(componentValue.ShortcutCode, keyText, vbTextCompare) = 0)
            Else
                declared = (componentValue.AccessKeyLetter = keyText)
            End If
            If declared Then declared = componentValue.TakesShortcut
            If declared Then
                If Not trapped Or Left$(componentValue.ComponentId, 4) = "mdl_" Then
                    ReDimUI.DispatchShape componentValue.ShapeName
                    ActivateDeclared = True
                    Exit Function
                End If
            End If
        End If
    Next orderedId
End Function

' True while Confirm's overlay is showing.
Friend Function ModalUp() As Boolean
    Dim overlay As ReDimUI

    If TryGetComponent("mdl_ov", overlay) Then
        ModalUp = overlay.IsVisible
    End If
End Function

' Esc on a modal: Cancel when it shows one, else OK.
Friend Sub CancelModal()
    Dim modalButton As ReDimUI

    If TryGetComponent("mdl_cancel", modalButton) Then
        If modalButton.IsFocusable Then
            ReDimUI.DispatchShape modalButton.ShapeName
            Exit Sub
        End If
    End If
    If TryGetComponent("mdl_ok", modalButton) Then
        ReDimUI.DispatchShape modalButton.ShapeName
    End If
End Sub

' One open list per app: a list opening, or a click on any other
' control, closes the rest.
Friend Sub CloseListsExcept(ByVal keepComponentId As String)
    Dim componentValue As ReDimUI

    RequireRole ROLE_APP, "CloseListsExcept"
    For Each componentValue In mComponents
        If componentValue.ComponentId <> keepComponentId Then
            componentValue.CloseDropList
        End If
    Next componentValue
End Sub

' Rows a transfer panel can draw; mirrors the renderer's header height
' (18), row height (20), and row inset (6). Keep in sync with
' ApplyTransferParts and SyncTransferRows.
Private Function TransferRowCapacity() As Long
    Dim panelH As Double

    panelH = mHeight - TRANSFER_HEADER_H
    If panelH < 30 Then panelH = 30
    TransferRowCapacity = Int((panelH - 6) / TRANSFER_ROW_H)
    If TransferRowCapacity < 1 Then TransferRowCapacity = 1
End Function

Private Sub EnsureCheckedSet()
    If mCheckedSet Is Nothing Then Set mCheckedSet = New Collection
End Sub

' Collection values joined into a repaint signature; values only, so no
' late-bound member access is involved.
Private Function JoinedSig(ByVal store As Collection) As String
    If store.Count > 0 Then JoinedSig = "|" & JoinedText(store, "|")
End Function

' A collection's values joined in order, or with asValues its item texts
' as the values they stand for, for a WritesTo state: one For Each into an
' array and one Join, where indexed reads and repeated concatenation both
' went quadratic on long lists.
Private Function JoinedText( _
    ByVal store As Collection, _
    ByVal joinWith As String, _
    Optional ByVal asValues As Boolean _
) As String
    Dim parts() As String
    Dim entry As Variant
    Dim idx As Long

    If store.Count = 0 Then Exit Function
    ReDim parts(1 To store.Count)
    For Each entry In store
        idx = idx + 1
        If asValues Then
            parts(idx) = ItemStateText(CStr(entry))
        Else
            parts(idx) = CStr(entry)
        End If
    Next entry
    JoinedText = Join(parts, joinWith)
End Function

' Checked items' values (or texts) in list order, joined for the
' WritesTo state value.
Private Function CheckedJoined() As String
    Dim parts() As String
    Dim selectedFlags() As Boolean
    Dim entry As Variant
    Dim idx As Long
    Dim takenCount As Long

    If mItems Is Nothing Or mCheckedSet Is Nothing Then Exit Function
    If mItems.Count = 0 Or mCheckedSet.Count = 0 Then Exit Function
    ReDim selectedFlags(1 To mItems.Count)
    For Each entry In mCheckedSet
        If CLng(entry) >= 1 And CLng(entry) <= mItems.Count Then
            selectedFlags(CLng(entry)) = True
        End If
    Next entry
    EnsureItemTexts
    ReDim parts(1 To mItems.Count)
    For idx = 1 To mItems.Count
        If selectedFlags(idx) Then
            takenCount = takenCount + 1
            parts(takenCount) = ItemStateText(mItemTexts(idx))
        End If
    Next idx
    If takenCount = 0 Then Exit Function
    ReDim Preserve parts(1 To takenCount)
    CheckedJoined = Join(parts, ", ")
End Function

Private Function IndexSetHas( _
    ByVal selectionSet As Collection, _
    ByVal rowNumber As Long _
) As Boolean
    Dim entry As Variant

    For Each entry In selectionSet
        If CLng(entry) = rowNumber Then
            IndexSetHas = True
            Exit Function
        End If
    Next entry
End Function

' Puts a number in a set of item numbers, or takes it out.
Private Sub SetInSet(ByVal indexSet As Collection, ByVal itemNumber As Long, ByVal wanted As Boolean)
    If IndexSetHas(indexSet, itemNumber) <> wanted Then IndexSetToggle indexSet, itemNumber
End Sub

Private Sub IndexSetToggle( _
    ByVal selectionSet As Collection, _
    ByVal rowNumber As Long _
)
    Dim idx As Long

    For idx = 1 To selectionSet.Count
        If CLng(selectionSet.Item(idx)) = rowNumber Then
            selectionSet.Remove idx
            Exit Sub
        End If
    Next idx
    selectionSet.Add rowNumber
End Sub

Private Sub PruneIndexSet( _
    ByVal selectionSet As Collection, _
    ByVal maxIndex As Long _
)
    Dim idx As Long

    For idx = selectionSet.Count To 1 Step -1
        If CLng(selectionSet.Item(idx)) > maxIndex Then
            selectionSet.Remove idx
        End If
    Next idx
End Sub

' Moves every selected row. The ascending pass keeps the rows' relative
' order in the target; the descending removal pass keeps yet-unremoved
' source indices stable. keptAfter, when given, is the selection the
' source keeps, in place before OnChange runs. True when rows moved.
Private Function TransferSelected( _
    ByVal hostApp As ReDimUI, _
    ByVal rightward As Boolean, _
    Optional ByVal keptAfter As Collection _
) As Boolean
    Dim sourceItems As Collection
    Dim targetItems As Collection
    Dim selectionSet As Collection
    Dim kept As Collection
    Dim selectedFlags() As Boolean
    Dim movingFlags() As Boolean
    Dim shownItems() As Long
    Dim shownTotal As Long
    Dim keptSelection As Collection
    Dim entry As Variant
    Dim idx As Long
    Dim anySelected As Boolean
    Dim fromPanel As Long

    fromPanel = IIf(rightward, 0, 1)
    Set sourceItems = ItemsOfPanel(fromPanel)
    Set targetItems = ItemsOfPanel(1 - fromPanel)
    Set selectionSet = mPanelSel(fromPanel)
    If sourceItems.Count = 0 Or selectionSet.Count = 0 Then Exit Function
    ReDim selectedFlags(1 To sourceItems.Count)
    ReDim movingFlags(1 To sourceItems.Count)
    For Each entry In selectionSet
        If CLng(entry) >= 1 And CLng(entry) <= sourceItems.Count Then
            selectedFlags(CLng(entry)) = True
        End If
    Next entry
    ' A row the filter hides keeps its selection but stays put.
    shownTotal = PanelShownRows(fromPanel, shownItems)
    For idx = 1 To shownTotal
        If selectedFlags(shownItems(idx)) Then
            movingFlags(shownItems(idx)) = True
            anySelected = True
        End If
    Next idx
    idx = 0
    If Not anySelected Then Exit Function
    ' One pass moves the selected rows to the target in their list order
    ' and rebuilds the source without them; removing by index would walk
    ' the list once per row. Selected rows the filter hid stay
    ' selected, renumbered.
    Set kept = New Collection
    Set keptSelection = New Collection
    For Each entry In sourceItems
        idx = idx + 1
        If movingFlags(idx) Then
            targetItems.Add CStr(entry)
        Else
            kept.Add CStr(entry)
            If selectedFlags(idx) Then keptSelection.Add kept.Count
        End If
    Next entry
    SetItemsOfPanel fromPanel, kept
    If keptAfter Is Nothing Then
        Set mPanelSel(fromPanel) = keptSelection
    Else
        Set mPanelSel(fromPanel) = keptAfter
    End If
    ItemsChanged
    Touch
    TransferSelected = True
    CommitTransferChange hostApp
End Function

Private Sub TransferAll(ByVal hostApp As ReDimUI, ByVal rightward As Boolean)
    Dim entry As Variant
    Dim shownItems() As Long
    Dim shownTotal As Long
    Dim idx As Long
    Dim fromPanel As Long
    Dim targetItems As Collection

    fromPanel = IIf(rightward, 0, 1)
    ' A filtered side moves every row it shows, as a selection would.
    If LenB(PanelFilter(fromPanel)) > 0 Then
        shownTotal = PanelShownRows(fromPanel, shownItems)
        If shownTotal = 0 Then Exit Sub
        Set mPanelSel(fromPanel) = New Collection
        For idx = 1 To shownTotal
            mPanelSel(fromPanel).Add shownItems(idx)
        Next idx
        TransferSelected hostApp, rightward
        Exit Sub
    End If
    If ItemsOfPanel(fromPanel).Count = 0 Then Exit Sub
    Set targetItems = ItemsOfPanel(1 - fromPanel)
    For Each entry In ItemsOfPanel(fromPanel)
        targetItems.Add CStr(entry)
    Next entry
    SetItemsOfPanel fromPanel, New Collection
    ItemsChanged
    Set mPanelSel(0) = New Collection
    Set mPanelSel(1) = New Collection
    Touch
    CommitTransferChange hostApp
End Sub

' A transfer panel's items: the available side is mItems, which the item
' API reads, and the chosen side mChosenItems.
Private Function ItemsOfPanel(ByVal panelIndex As Long) As Collection
    If panelIndex = 0 Then
        Set ItemsOfPanel = mItems
    Else
        Set ItemsOfPanel = mChosenItems
    End If
End Function

Private Sub SetItemsOfPanel(ByVal panelIndex As Long, ByVal panelList As Collection)
    If panelIndex = 0 Then
        Set mItems = panelList
    Else
        Set mChosenItems = panelList
    End If
End Sub

' A user transfer writes the chosen list (joined with a comma and space)
' to state and fires OnChange once. Selection clicks fire nothing.
Private Sub CommitTransferChange(ByVal hostApp As ReDimUI)
    If LenB(mWritesToKey) > 0 Then
        WriteOwnKey hostApp, JoinedText(mChosenItems, ", ", True)
    End If
    RunChangeHandler hostApp
End Sub

Friend Function CanClick() As Boolean
    If Not mVisible Or Not mEnabled Or mBusy Then Exit Function
    ' A float field and a transfer list take every click, so the second
    ' of a double click reaches them: it selects a field's word or moves
    ' a transfer row across. A table's second click on a header flips the
    ' sort, and an open calendar takes quick clicks on its month arrows.
    If Not IsFloatField() And mKind <> KIND_TRANSFER And mKind <> KIND_TABLE _
        And Not (mKind = KIND_DATE And mSelectOpen) Then
        If GetTickCount64() - mLastClickMs < CLICK_DEBOUNCE_MS Then Exit Function
    End If
    CanClick = True
End Function

Friend Sub MarkClicked()
    mLastClickMs = GetTickCount64()
End Sub

' Locals here must not reuse member names: VBA identifiers are
' case-insensitive, so a local named ownerApp would shadow the OwnerApp
' property and Set ownerApp = OwnerApp would self-assign Nothing.
Friend Sub RunClickBehavior()
    Dim hostApp As ReDimUI
    Dim clickedPart As String

    ' The click Excel delivers for the release of a held press that
    ' already repeated.
    If GetTickCount64() < mHoldSuppressUntilMs Then Exit Sub
    Set hostApp = OwnerApp
    clickedPart = ReDimUI.SenderPart
    Select Case mKind
        Case KIND_TOGGLE
            mChecked = Not mChecked
            If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, mChecked
            Touch
        Case KIND_INPUT
            If clickedPart = "cx" Then
                ClearFieldText hostApp
            ElseIf IsFloatField() Then
                ClickField hostApp
            Else
                ' The frame covers the anchor cell and takes the click, so
                ' the click selects that cell: typing lands in the grid and
                ' F2 edits in place, as if the cell itself was clicked.
                SelectInputCell hostApp.Sheet
            End If
            Exit Sub
        Case KIND_COMBO
            If clickedPart = "cx" Then
                ClearFieldText hostApp
                Exit Sub
            ElseIf clickedPart = "optn" Then
                ' The empty row is a message, not an option.
                Exit Sub
            ElseIf clickedPart = "optu" Or clickedPart = "optd" Then
                PageDropList (clickedPart = "optd")
                Exit Sub
            ElseIf Left$(clickedPart, 3) = "opt" _
                And IsNumeric(Mid$(clickedPart, 4)) Then
                ' Clicked window rows map through the scroll offset to
                ' their absolute match index. A pick that leaves the value
                ' as it was runs no handlers.
                If Not PickComboItem(hostApp, _
                    mListOffset + CLng(Mid$(clickedPart, 4))) Then
                    Exit Sub
                End If
            ElseIf IsFloatField() Then
                ' The caret glyph toggles the list; the face takes the
                ' caret like any field.
                If clickedPart = "caret" _
                    And ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then
                    ToggleDropList hostApp.Sheet
                Else
                    ClickField hostApp
                End If
                Exit Sub
            Else
                ' Cell-backed: the face covers the anchor cell, so a click
                ' selects the cell for typing as well as toggling the list.
                SelectInputCell hostApp.Sheet
                ToggleDropList hostApp.Sheet
                Exit Sub
            End If
        Case KIND_SELECT
            If clickedPart = "optn" Then
                Exit Sub
            ElseIf clickedPart = "optu" Or clickedPart = "optd" Then
                PageDropList (clickedPart = "optd")
                Exit Sub
            ElseIf Left$(clickedPart, 3) = "opt" _
                And IsNumeric(Mid$(clickedPart, 4)) Then
                Dim pickedItem As Long
                pickedItem = ListItemAtRow(CLng(Mid$(clickedPart, 4)))
                If Not ItemPickable(pickedItem) Then Exit Sub
                ' Re-picking the selection only closes the list: nothing
                ' changed, so nothing is written and no handler runs.
                If Not PickSelectItem(hostApp, pickedItem) Then Exit Sub
            Else
                ToggleDropList hostApp.Sheet
                ' A Filterable list opened by a click takes the keys, so
                ' typing filters it, and so does a menu, whose AccessKey
                ' and Shortcut open it through this click: the arrows and
                ' Esc went to the sheet.
                If (mFilterable Or mIsMenu) And mSelectOpen Then TakeFocus hostApp, False
                Exit Sub
            End If
        Case KIND_TICKBOX
            mChecked = Not mChecked
            If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, mChecked
            Touch
        Case KIND_CHECKLIST
            ' Select-all follows the convention: mixed or none checks
            ' everything, only the all-checked state unchecks. Falls
            ' through so OnChange fires once per toggle, bulk included.
            Dim checkPart As String
            Dim checkRow As Long
            checkPart = clickedPart
            If checkPart = "lu" Or checkPart = "ld" Then
                PageRowList (checkPart = "ld")
                Exit Sub
            ElseIf checkPart = "mb" Or checkPart = "mt" Then
                checkRow = 0
            ElseIf LenB(checkPart) = 0 Then
                checkRow = 1
            ElseIf IsNumeric(Mid$(checkPart, 2)) Then
                checkRow = CLng(Mid$(checkPart, 2))
            Else
                Exit Sub
            End If
            If Not ToggleCheckRow(hostApp, checkRow) Then Exit Sub
        Case KIND_TRANSFER
            Dim transferPart As String
            Dim transferRow As Long
            Dim clickedPanel As Long
            transferPart = clickedPart
            EnsureTransferCollections
            If transferPart = "alu" Or transferPart = "ald" _
                Or transferPart = "clu" Or transferPart = "cld" Then
                PageTransferPanel transferPart
            ElseIf TransferRowOf(transferPart, clickedPanel, transferRow) Then
                ' Window rows map through the scroll offset and the filter.
                ' A double click is two clicks on one item: a move or a
                ' page between them puts another item in the row, which a
                ' second click then moved across.
                If RowDoubleClicked(transferPart & vbTab & _
                    TransferItemWords(clickedPanel, transferRow)) Then
                    MoveTransferRow hostApp, (clickedPanel = 0), transferRow
                Else
                    IndexSetToggle mPanelSel(clickedPanel), transferRow
                    PlaceKeyCursor clickedPanel, transferRow
                    Touch
                End If
            ElseIf transferPart = "mvr" Then
                TransferSelected hostApp, True
            ElseIf transferPart = "mvl" Then
                TransferSelected hostApp, False
            ElseIf transferPart = "mvar" Then
                TransferAll hostApp, True
            ElseIf transferPart = "mval" Then
                TransferAll hostApp, False
            ElseIf transferPart = "mvu" Or transferPart = "mvd" Then
                ReorderChosen hostApp, (transferPart = "mvu"), False
            End If
            Exit Sub
        Case KIND_DATE
            If Not ClickCalendar(hostApp, clickedPart) Then Exit Sub
        Case KIND_TABLE
            If Not ClickTable(hostApp, clickedPart) Then Exit Sub
        Case KIND_EXPANDER
            ToggleExpander hostApp
        Case KIND_TABS
            Dim tabPicked As Long
            If Left$(clickedPart, 2) = "tb" _
                And IsNumeric(Mid$(clickedPart, 3)) Then
                tabPicked = CLng(Mid$(clickedPart, 3))
            End If
            If Not SelectTab(hostApp, tabPicked) Then Exit Sub
        Case KIND_RADIO
            Dim rowNumber As Long
            If clickedPart = "lu" Or clickedPart = "ld" Then
                PageRowList (clickedPart = "ld")
                Exit Sub
            ElseIf LenB(clickedPart) = 0 Then
                rowNumber = 1
            ElseIf IsNumeric(Mid$(clickedPart, 2)) Then
                rowNumber = CLng(Mid$(clickedPart, 2))
            End If
            If Not SelectRadioRow(hostApp, rowNumber) Then Exit Sub
        Case KIND_STEPPER
            Dim stepped As Double
            If clickedPart = "minus" Then
                stepped = mValue - mSliderStep
            ElseIf clickedPart = "plus" Then
                stepped = mValue + mSliderStep
            Else
                Exit Sub
            End If
            If Not SetStepperValue(hostApp, stepped) Then Exit Sub
        Case KIND_SLIDEBAR
            ' Drags are handled by the pump's press watch; the release
            ' click arrives here and is swallowed by the suppress window.
            ' A tap with the pump disarmed still sets via this fallback.
            If Not mSlideTracking Then
                If GetTickCount64() >= mSlideSuppressUntilMs Then
                    HandleSlideClick hostApp
                End If
            End If
            Exit Sub
        Case KIND_TOAST
            ' Any click puts the toast away at once, fading from here: a
            ' dismissal left to the countdown was undone while the pointer
            ' rested on the toast, which holds the countdown. The action
            ' button runs its handler and the card runs OnClick; the close
            ' button runs nothing. Handler errors reach the app's handler.
            ' A toast already on its way out takes no more clicks, so the
            ' second click of a double-click runs nothing twice.
            If mToastExiting Then Exit Sub
            BeginToastExit
            Select Case clickedPart
                Case "ta"
                    If LenB(mToastActionProc) > 0 Then
                        ReDimUI.RunHandlerAs hostApp, Me, mToastActionProc
                    End If
                Case "tx"
                Case Else
                    RunClickHandlers hostApp
            End Select
            Exit Sub
    End Select
    RunClickHandlers hostApp
End Sub

' A committed change's OnChange: a field's commit, a slider's release, a
' transfer list's move. It runs with the control as ReDimUI.Sender, and
' a failure goes to the app's error sink, where these paths once
' swallowed it with no trace.
Private Sub RunChangeHandler(ByVal hostApp As ReDimUI)
    If LenB(mClickProc) = 0 Then Exit Sub
    ReDimUI.RunHandlerAs hostApp, Me, mClickProc
End Sub

' What a click, or a keyboard pick standing in for one, runs after the
' component's own work: the async op when OnClickAsync registered one,
' otherwise the OnClick or OnChange procedure, then any navigation. A
' dialog's button closes the dialog first, so a handler that opens
' another Confirm keeps it open and focus returns before it looks. The
' handler runs with the control as ReDimUI.Sender, from a key as from a
' click, and one that fails goes to the app's error sink and navigates
' nowhere.
Private Sub RunClickHandlers(ByVal hostApp As ReDimUI)
    Dim handlerRan As Boolean

    If LenB(mAsyncClickProc) > 0 Then
        hostApp.StartAsyncClick Me, mAsyncClickProc
        Exit Sub
    End If
    If mCloseModalOnClick Then hostApp.HideModal
    handlerRan = True
    If LenB(mClickProc) > 0 Then handlerRan = ReDimUI.RunHandlerAs(hostApp, Me, mClickProc)
    ' A dialog that waited behind this one shows once its answer's handler
    ' has run, after any dialog the handler put up in reply.
    If mCloseModalOnClick Then hostApp.ShowQueuedConfirm
    If Not handlerRan Then Exit Sub
    If LenB(mNavTargetId) > 0 Then ReDimUI.Navigate mNavTargetId
End Sub

Private Function ItemAt(ByVal itemNumber As Long) As String
    If mItems Is Nothing Then Exit Function
    If itemNumber < 1 Or itemNumber > mItems.Count Then Exit Function
    EnsureItemTexts
    ItemAt = mItemTexts(itemNumber)
End Function

' Called after every change to mItems: the text snapshot and the cached
' list matches are rebuilt on next use.
Private Sub ItemsChanged()
    mItemTextsCurrent = False
    Set mListMatches = Nothing
    mItemsVersion = mItemsVersion + 1
End Sub

Private Sub EnsureItemTexts()
    Dim entry As Variant
    Dim idx As Long

    If mItemTextsCurrent Then Exit Sub
    Erase mItemTexts
    If Not mItems Is Nothing Then
        If mItems.Count > 0 Then
            ReDim mItemTexts(1 To mItems.Count)
            For Each entry In mItems
                idx = idx + 1
                mItemTexts(idx) = CStr(entry)
            Next entry
        End If
    End If
    mItemTextsCurrent = True
End Sub

' The OnClickAsync path: a per-button op that disables the button, runs the
' procedure through the pump, and restores the button on completion.
Friend Sub StartAsyncClick( _
    ByVal clickedComponent As ReDimUI, _
    ByVal handlerProc As String _
)
    Dim opValue As ReDimUI

    RequireRole ROLE_APP, "StartAsyncClick"
    Set opValue = Async("click_" & clickedComponent.ComponentId)
    If opValue.OpIsRunning Then Exit Sub
    opValue.ConfigureClickOp handlerProc, clickedComponent.ComponentId
    opValue.Start
End Sub

Friend Sub SetBusy(ByVal flag As Boolean)
    mBusy = flag
    Touch
End Sub

Private Sub Touch()
    Dim hostApp As ReDimUI

    If LenB(mOwnerAppId) = 0 Then Exit Sub
    If Not ReDimUI.HasApp(mOwnerAppId) Then Exit Sub
    Set hostApp = ReDimUI.App(mOwnerAppId)
    ' A member's change may move the members after it: its stack lays
    ' out again the next time any of them asks for a slot.
    If LenB(mStackId) > 0 Then hostApp.NoteStackTouched mStackId
    hostApp.NotifyComponentTouched mComponentId
End Sub

' =====================================================================
' Component rendering
' =====================================================================

Friend Property Get ShapeName() As String
    ShapeName = SHAPE_PREFIX & mOwnerAppId & "_" & mComponentId
End Property

Friend Sub Apply( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal hostApp As ReDimUI _
)
    Dim mainShape As Shape
    Dim boundsKey As String

    RequireRole ROLE_COMPONENT, "Apply"
    ResolveBindings hostApp
    If mKind = KIND_STEPPER Or mKind = KIND_SLIDEBAR Then HoldValueInRange
    ' A control hidden with its list or calendar open closes it, which
    ' otherwise sprang open again when the control showed; so does one
    ' disabled, whose open list looked live and took no clicks.
    If mSelectOpen And (Not mVisible Or Not mEnabled) Then
        mSelectOpen = False
        mListHighlight = 0
    End If
    ' Feature steps run only for controls that use the feature: VBA pays
    ' for each procedure's first call in a session, and a cold build
    ' paid for steps that had nothing to do.
    If LenB(mTabOwnerId) > 0 Or LenB(mStackId) > 0 Or mTabShut Then
        RefreshTabShut hostApp
    End If
    If mKind = KIND_EXPANDER Then
        If mChecked Then
            mIconGlyph = ReDimUI.IconGlyph("ChevronDown")
        Else
            mIconGlyph = ReDimUI.IconGlyph("ChevronRight")
        End If
    End If
    ' A control hidden before its first draw, as one on a tab not shown
    ' is, draws when it first shows: drawn hidden, every panel of an app's
    ' tabs cost most of its first render.
    If DrawWaits(hostApp) Then Exit Sub
    ' A composite hides by hiding its shapes at once, and shows again the
    ' ones that showed; drawn both ways part by part, it was most of a tab
    ' switch.
    If SweepsVisibility(hostSheet, themeValue, hostApp) Then Exit Sub
    ' A theme swapped, or edited in place, restyles the control in full:
    ' its diffs compare fills and words, and a look can change a border
    ' or a font and keep those.
    If mAppliedThemeRevision <> themeValue.ThemeRevision Then
        mAppliedThemeRevision = themeValue.ThemeRevision
        mThemeOnly = mAppliedValid
        mAppliedValid = False
    End If
    EnsureGeometryResolved hostSheet, hostApp
    Set mainShape = EnsureShape(hostSheet)
    ApplyGeometry mainShape
    ApplyStyle mainShape, themeValue
    ApplyText mainShape, themeValue
    ApplyBehavior mainShape, hostSheet
    ApplyKindExtras mainShape, hostSheet, themeValue
    If IsFloatField() Then
        ApplyClearButton mainShape, hostSheet, themeValue
        ApplyFieldNotes hostSheet, themeValue
    Else
        ' A float field moved to a cell with At leaves its float parts:
        ' the length count and the clear button stayed where it was.
        If LenB(mAppliedCountSig) > 0 Then
            mAppliedCountSig = vbNullString
            DropPart hostSheet, "mc"
        End If
        If LenB(mAppliedClearSig) > 0 Then
            mAppliedClearSig = vbNullString
            DropPart hostSheet, "cx"
        End If
        If (IsPickKind() And (mRequired Or LenB(mErrorText) > 0)) _
            Or LenB(mAppliedMessageSig) > 0 Then
            ApplyFieldNotes hostSheet, themeValue
        End If
    End If
    If LenB(mCaptionText) > 0 Or LenB(mAppliedCaptionSig) > 0 _
        Or LenB(mHintText) > 0 Or LenB(mAppliedHintSig) > 0 Then
        ApplyAdornments hostSheet, themeValue
    End If
    If LenB(mBadgeText) > 0 Or LenB(mAppliedBadgeSig) > 0 Then
        ApplyBadgePart hostSheet, themeValue
    End If
    If LenB(mAppliedRingSig) > 0 _
        Or ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId) Then
        ApplyFocusRing hostSheet, themeValue
    End If
    ApplyAltText mainShape
    mAppliedValid = True
    mThemeOnly = False
    mDrawnVisible = mVisible
    ' A control that moved or resized since it was drawn, by a builder, by
    ' its stack, or by text it grew to, moves what is placed against it;
    ' a first draw leaves that to the render in progress. Only a field's
    ' growth moved them.
    boundsKey = CStr(BoundsLeft) & ":" & CStr(BoundsTop) & ":" & CStr(BoundsRight) & _
        ":" & CStr(BoundsHeight)
    If LenB(mAppliedBoundsKey) > 0 And boundsKey <> mAppliedBoundsKey Then
        mAppliedBoundsKey = boundsKey
        hostApp.ReapplyDependents mComponentId
    ElseIf LenB(mAppliedBoundsKey) = 0 Then
        ' A first draw moves the dependents drawn before it, as a control
        ' made before its anchor is: those placed themselves against
        ' bounds the anchor had not reached, a switch's caption unmeasured.
        mAppliedBoundsKey = boundsKey
        hostApp.ReapplyDependents mComponentId, True
    End If
    mAppliedBoundsKey = boundsKey
    If mKind = KIND_TABS Or mKind = KIND_EXPANDER Then SyncTabPanels hostApp
    If mKind = KIND_STACK Then MoveStackMembers hostSheet, themeValue, hostApp
    If LenB(mStackId) > 0 Then NoteFlow hostApp, themeValue
End Sub

' Whether a draw waits until the control shows: hidden, not drawn yet,
' and on a sheet that held none of the app's shapes when it mounted, so
' no shape of the control is there to hide. A cell-backed field draws
' anyway, since its cell shows unless the field hides it.
Private Function DrawWaits(ByVal hostApp As ReDimUI) As Boolean
    If mVisible Or LenB(mAppliedBoundsKey) > 0 Then Exit Function
    If Not hostApp.SurfaceFresh Then Exit Function
    If (mKind = KIND_INPUT Or mKind = KIND_COMBO) And LenB(mAnchor) > 0 Then Exit Function
    DrawWaits = True
End Function

' A composite that hides hides every shape of its own in one call, noting
' the ones that showed, and draws nothing more while hidden but what it
' carries (CarryHidden). Shown again, those shapes show in one call and
' the draw goes on as ever, so whatever changed meanwhile draws against
' the look it had when it hid. When a shape went meanwhile, the rest show
' one by one and every part draws anew, as for a main shape made again.
' Only on a sheet where the app recorded every shape it drew, and never
' with a list, calendar, ring, cursor, or tip up, whose parts come and
' go. True when the draw is done.
Private Function SweepsVisibility( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal hostApp As ReDimUI _
) As Boolean
    Dim drawnNames As Collection
    Dim shownNames As Collection
    Dim drawnName As Variant

    If mSwept Then
        If Not mVisible Then
            CarryHidden themeValue, hostApp
            SweepsVisibility = True
            Exit Function
        End If
        mSwept = False
        If Not SetShapesVisible(hostSheet, mSweptShown, msoTrue) Then
            ShowShapesLeft hostSheet, mSweptShown
            ForgetPartSignatures
            mAppliedValid = False
            mThemeOnly = False
        End If
        mAppliedVisible = True
        Set mSweptShown = Nothing
        Exit Function
    End If
    If mVisible Or Not mDrawnVisible Or Not mAppliedValid Then Exit Function
    If Not SweepsItsParts() Then Exit Function
    ' A picker's calendar card is up exactly while its calendar is.
    If mKind = KIND_DATE Then
        If Not hostApp.ShapeSurelyAbsent(ShapeName & PART_SEPARATOR & "cb") Then Exit Function
    End If
    Set drawnNames = hostApp.DrawnNamesOf(ShapeName)
    If drawnNames Is Nothing Then Exit Function
    If drawnNames.Count = 0 Then Exit Function
    Set shownNames = New Collection
    On Error GoTo NoSweep
    For Each drawnName In drawnNames
        If Len(drawnName) > Len(ShapeName) Then
            If TransientPart(LCase$(Mid$(drawnName, Len(ShapeName) + Len(PART_SEPARATOR) + 1))) Then
                Exit Function
            End If
        End If
        If hostSheet.Shapes(CStr(drawnName)).Visible = msoTrue Then shownNames.Add drawnName
    Next drawnName
    On Error GoTo 0
    If Not SetShapesVisible(hostSheet, shownNames, msoFalse) Then Exit Function
    mSwept = True
    Set mSweptShown = shownNames
    mAppliedVisible = False
    mDrawnVisible = False
    SweepsVisibility = True
    CarryHidden themeValue, hostApp
NoSweep:
End Function

' What a hidden composite's draw still does for other controls, as the
' end of Apply does: a tab strip's panels hide with it, and a stack's
' member tells its stack, which lays out again without it.
Private Sub CarryHidden(ByVal themeValue As ReDimUI, ByVal hostApp As ReDimUI)
    If mKind = KIND_TABS Then SyncTabPanels hostApp
    If LenB(mStackId) > 0 Then NoteFlow hostApp, themeValue
End Sub

' The kinds drawn from many parts, which hide and show all at once: the
' lists, pickers, and switches, a tab strip, and a field that floats.
Private Function SweepsItsParts() As Boolean
    Select Case mKind
        Case KIND_RADIO, KIND_CHECKLIST, KIND_TRANSFER, KIND_TABLE, KIND_TICKBOX, _
            KIND_STEPPER, KIND_SLIDEBAR, KIND_SELECT, KIND_DATE, KIND_SPARKLINE, _
            KIND_TOGGLE, KIND_PROGRESS, KIND_TABS
            SweepsItsParts = True
        Case KIND_COMBO, KIND_INPUT
            SweepsItsParts = IsFloatField()
    End Select
End Function

' Shows or hides the named shapes in one ShapeRange call; False when a
' name is gone or the call fails. No names is done at once.
Private Function SetShapesVisible( _
    ByVal hostSheet As Worksheet, _
    ByVal shapeNames As Collection, _
    ByVal visibleState As MsoTriState _
) As Boolean
    Dim nameList() As String
    Dim drawnName As Variant
    Dim idx As Long

    If shapeNames Is Nothing Then Exit Function
    If shapeNames.Count = 0 Then
        SetShapesVisible = True
        Exit Function
    End If
    ReDim nameList(1 To shapeNames.Count)
    For Each drawnName In shapeNames
        idx = idx + 1
        nameList(idx) = drawnName
    Next drawnName
    On Error GoTo Failed
    hostSheet.Shapes.Range(nameList).Visible = visibleState
    SetShapesVisible = True
Failed:
End Function

' Shows the named shapes still on the sheet one at a time, for when one
' of them is gone and the single call refused them all.
Private Sub ShowShapesLeft(ByVal hostSheet As Worksheet, ByVal shapeNames As Collection)
    Dim drawnName As Variant

    If shapeNames Is Nothing Then Exit Sub
    On Error Resume Next
    For Each drawnName In shapeNames
        hostSheet.Shapes(CStr(drawnName)).Visible = msoTrue
    Next drawnName
    On Error GoTo 0
End Sub

Private Sub ApplyAltText(ByVal mainShape As Shape)
    Dim described As String

    described = AccessibleDescription()
    If described = mAppliedAltText Then
        If mAppliedValid Or mThemeOnly Or LenB(described) = 0 Then Exit Sub
    End If
    mAppliedAltText = described
    On Error Resume Next
    mainShape.AlternativeText = described
    On Error GoTo 0
End Sub

' What a screen reader says for the control: the AltText override, or
' its caption, its text, its role, and the state that matters for the
' kind. Labels,
' cards, and toasts are their text, which a reader already gets, so
' they carry none; typed field text stays out for the same reason, and
' progress reads in 5 percent steps. Each of those would otherwise
' cost a write on the hottest update paths.
Private Function AccessibleDescription() As String
    Dim described As String

    If LenB(mAltText) > 0 Then
        AccessibleDescription = mAltText
        Exit Function
    End If
    Select Case mKind
        Case KIND_BUTTON
            If LenB(mText) = 0 And Len(mIconName) > 1 Then
                described = Phrase(UI_ALT_BUTTON, mIconName)
            Else
                described = Phrase(UI_ALT_BUTTON, mText)
            End If
            If mBusy Then described = described & ", " & Phrase(UI_ALT_BUSY)
        Case KIND_PROGRESS
            described = Phrase(UI_ALT_PROGRESS, CLng(ProgressPercent() / 5) * 5)
        Case KIND_SPINNER
            described = Phrase(UI_ALT_SPINNER)
        Case KIND_TOGGLE
            If mChecked Then
                described = Phrase(UI_ALT_SWITCH_ON)
            Else
                described = Phrase(UI_ALT_SWITCH_OFF)
            End If
            If LenB(mText) > 0 Then described = mText & ", " & described
        Case KIND_INPUT
            described = Phrase(UI_ALT_EDIT_FIELD)
            If mMasked Then described = described & ", " & Phrase(UI_ALT_MASKED)
            If LenB(mPlaceholder) > 0 Then described = described & ", " & mPlaceholder
        Case KIND_COMBO
            described = Phrase(UI_ALT_COMBO_BOX)
            If LenB(mPlaceholder) > 0 Then described = described & ", " & mPlaceholder
        Case KIND_SELECT
            If mIsMenu Then
                described = Phrase(UI_ALT_MENU_BUTTON, mText)
            ElseIf CLng(mValue) >= 1 And CLng(mValue) <= ItemCount Then
                described = Phrase(UI_ALT_DROP_DOWN, ItemAt(CLng(mValue)))
            Else
                described = Phrase(UI_ALT_DROP_DOWN, mText)
            End If
        Case KIND_TICKBOX
            If mChecked Then
                described = Phrase(UI_ALT_CHECKED, mText)
            Else
                described = Phrase(UI_ALT_NOT_CHECKED, mText)
            End If
        Case KIND_RADIO
            described = Phrase(UI_ALT_RADIO_GROUP)
            If CLng(mValue) >= 1 And CLng(mValue) <= ItemCount Then
                described = described & ", " & Phrase(UI_ALT_ITEM_SELECTED, ItemAt(CLng(mValue)))
            End If
        Case KIND_STEPPER
            described = Phrase(UI_ALT_STEPPER, mValue)
        Case KIND_SLIDEBAR
            described = Phrase(UI_ALT_SLIDER, mValue)
        Case KIND_TRANSFER
            described = Phrase(UI_ALT_TRANSFER_LIST)
        Case KIND_CHECKLIST
            EnsureCheckedSet
            described = Phrase(UI_ALT_CHECK_LIST, mCheckedSet.Count, ItemCount)
        Case KIND_IMAGE
            described = Phrase(UI_ALT_IMAGE)
        Case KIND_SKELETON
            described = Phrase(UI_ALT_LOADING)
        Case KIND_SPARKLINE
            described = SparklineSummary()
        Case KIND_EXPANDER
            If mChecked Then
                described = Phrase(UI_ALT_EXPANDED, mText)
            Else
                described = Phrase(UI_ALT_COLLAPSED, mText)
            End If
        Case KIND_TABLE
            If mTableRows = 1 Then
                described = Phrase(UI_ALT_TABLE_ONE_ROW)
            Else
                described = Phrase(UI_ALT_TABLE, mTableRows)
            End If
            If mSortColumn > 0 Then
                If mSortDescending Then
                    described = described & ", " & _
                        Phrase(UI_ALT_SORTED_DESCENDING, mTableHeads(mSortColumn))
                Else
                    described = described & ", " & _
                        Phrase(UI_ALT_SORTED_ASCENDING, mTableHeads(mSortColumn))
                End If
            End If
            If LenB(mTableFilter) > 0 Or LenB(mBoundFilterSig) > 0 Then
                EnsureTableShown
                described = described & ", " & Phrase(UI_ALT_SHOWN, mTableShownCount)
            End If
            If CLng(mValue) >= 1 And CLng(mValue) <= mTableRows Then
                described = described & ", " & Phrase(UI_ALT_ITEM_SELECTED, _
                    TableCellText(1, mTableCells(1, CLng(mValue))))
            End If
        Case KIND_DATE
            If mValue <> 0 Then
                described = Phrase(UI_ALT_DATE_PICKER, FormatDateTime(CDate(mValue), vbLongDate))
            Else
                described = Phrase(UI_ALT_DATE_PICKER, mText)
            End If
        Case KIND_TABS
            described = Phrase(UI_ALT_TABS)
            If ShownTab() >= 1 Then
                described = described & ", " & _
                    Phrase(UI_ALT_TAB_SELECTED, ItemAt(ShownTab()), ShownTab(), ItemCount)
            End If
    End Select
    ' The caption names the field, as a label tied to a native control
    ' does, so it leads.
    If LenB(mCaptionText) > 0 And LenB(described) > 0 Then
        described = mCaptionText & ", " & described
    End If
    If Not mEnabled And LenB(described) > 0 Then
        described = described & ", " & Phrase(UI_ALT_UNAVAILABLE)
    End If
    If LenB(mAccessKey) > 0 And LenB(described) > 0 Then
        described = described & ", Alt+" & UCase$(mAccessKey)
    End If
    If LenB(mShortcut) > 0 And LenB(described) > 0 Then
        described = described & ", " & ShortcutLabel(mShortcut)
    End If
    ' The tooltip is read with the control: the reason while disabled.
    If LenB(described) > 0 Then
        If Not mEnabled And LenB(mDisabledReason) > 0 Then
            described = described & ", " & mDisabledReason
        ElseIf LenB(mTooltip) > 0 Then
            described = described & ", " & mTooltip
        End If
    End If
    AccessibleDescription = described
End Function

' Whether the control follows its WritesTo key: a control whose one
' value the key holds, and no BindValue naming a key of its own. Check
' lists and transfer lists write a joined list, which an item holding
' ", " would split wrongly, and a cell-backed field keeps its value in
' the cell.
Private Function FollowsWritesTo() As Boolean
    If LenB(mWritesToKey) = 0 Then Exit Function
    If LenB(mBindValueKey) > 0 And Not SameStateKey(mBindValueKey, mWritesToKey) Then
        Exit Function
    End If
    Select Case mKind
        Case KIND_TOGGLE, KIND_TICKBOX, KIND_EXPANDER, KIND_STEPPER, KIND_SLIDEBAR, _
            KIND_DATE, KIND_RADIO, KIND_TABS
            FollowsWritesTo = True
        Case KIND_SELECT
            FollowsWritesTo = Not mIsMenu
        Case KIND_INPUT, KIND_COMBO
            FollowsWritesTo = IsFloatField()
    End Select
End Function

' Shows a state value on the control, without writing state or firing
' anything, the way the control's own writes would read back; True once
' shown. Empty or Null clears a pick. A value the control cannot show
' yet (an item not loaded, a field that has the keys and whose typing is
' not overwritten) leaves it as it is and returns False, so the next
' draw tries again.
Private Function TakeStateValue(ByVal hostApp As ReDimUI, ByRef stateValue As Variant) As Boolean
    Dim namedItem As Long
    Dim takenDay As Double
    Dim currentItem As Long

    If IsObject(stateValue) Or IsArrayValue(stateValue) Then Exit Function
    Select Case mKind
        Case KIND_TOGGLE, KIND_TICKBOX, KIND_EXPANDER
            If VarType(stateValue) <> vbBoolean And Not IsNumeric(stateValue) Then
                Exit Function
            End If
            mChecked = CBool(stateValue)
        Case KIND_STEPPER, KIND_SLIDEBAR
            ' Apply keeps the value inside the range once bindings resolve.
            If Not IsNumeric(stateValue) Then Exit Function
            mValue = CDbl(stateValue)
        Case KIND_DATE
            If IsEmpty(stateValue) Or IsNull(stateValue) Then
                mValue = 0
            ElseIf DayFromState(stateValue, takenDay) Then
                mValue = takenDay
            Else
                Exit Function
            End If
        Case KIND_SELECT, KIND_RADIO, KIND_TABS
            ' A pick on an item that already names the value stays, so of
            ' items sharing a value the one picked keeps its place.
            currentItem = CLng(mValue)
            If mKind = KIND_TABS Then currentItem = ShownTab()
            If Not ItemNamesState(currentItem, stateValue) Then
                namedItem = ItemPositionOf(stateValue)
                If namedItem = 0 And Not (IsEmpty(stateValue) Or IsNull(stateValue)) Then
                    Exit Function
                End If
                mValue = namedItem
            End If
        Case KIND_INPUT, KIND_COMBO
            If ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId) Then Exit Function
            ' A combo writes a named item's value; it shows the item, and
            ' takes it as its item, which its open list marks. Its item
            ' stays when it names the value, as a select's pick does.
            If mKind = KIND_COMBO Then
                namedItem = CLng(mValue)
                If Not ItemNamesState(namedItem, stateValue) Then
                    namedItem = ItemPositionOf(stateValue)
                End If
            End If
            If namedItem > 0 Then
                mText = ItemAt(namedItem)
            ElseIf IsNull(stateValue) Then
                mText = vbNullString
            Else
                mText = HeldFieldText(ValueWords(stateValue))
            End If
            If mKind = KIND_COMBO Then mValue = namedItem
            mCaretPos = Len(mText)
            mSelAnchor = mCaretPos
    End Select
    ' A Required message goes once state fills the control.
    If mValidationLive Then RecheckPick hostApp
    TakeStateValue = True
End Function

' A state value as a picked day: a date, date text, or a number in the
' range a date holds (a numeric string counts, as persisted state often
' is one). Date text comes first, though it may read as a number too, as
' "27.09.2026" does under German settings, dots taken as thousands marks;
' a plain number such as "12.5" stays a serial.
Private Function DayFromState(ByRef stateValue As Variant, ByRef takenDay As Double) As Boolean
    Dim serial As Double

    If VarType(stateValue) = vbDate Then
        takenDay = CDbl(DayOnly(stateValue))
    ElseIf IsDateText(stateValue) Then
        takenDay = CDbl(DayOnly(CDate(stateValue)))
    ElseIf IsNumeric(stateValue) Then
        serial = CDbl(stateValue)
        If serial < DAY_SERIAL_FIRST Or serial >= DAY_SERIAL_LAST + 1 Then Exit Function
        takenDay = CDbl(DayOnly(CDate(serial)))
    Else
        Exit Function
    End If
    DayFromState = True
End Function

Private Function IsDateText(ByRef stateValue As Variant) As Boolean
    If VarType(stateValue) <> vbString Then Exit Function
    If Not IsDate(stateValue) Then Exit Function
    IsDateText = Not PlainNumberWords(CStr(stateValue))
End Function

' The item a state value names, as the control writes one: by the
' item's value where it has one, else by its text; 0 for none. Empty
' and Null name no item, and a group header is never one.
Private Function ItemPositionOf(ByRef stateValue As Variant) As Long
    Dim idx As Long

    If IsEmpty(stateValue) Or IsNull(stateValue) Then Exit Function
    If IsObject(stateValue) Or IsArrayValue(stateValue) Then Exit Function
    For idx = 1 To ItemCount
        If ItemNamesState(idx, stateValue) Then
            ItemPositionOf = idx
            Exit Function
        End If
    Next idx
End Function

' Whether an item is the one a state value names: a number matches an
' item's numeric value, anything else its value or text as text, in any
' case, as ItemPosition and typing find an item. A group header, an item
' with no nameable value, Empty, and Null match nothing.
Private Function ItemNamesState(ByVal itemNumber As Long, ByRef stateValue As Variant) As Boolean
    Dim itemValue As Variant

    If itemNumber < 1 Or itemNumber > ItemCount Then Exit Function
    If IsEmpty(stateValue) Or IsNull(stateValue) Then Exit Function
    If IsObject(stateValue) Or IsArrayValue(stateValue) Then Exit Function
    If IsGroupHeader(itemNumber) Then Exit Function
    AssignVariant itemValue, ItemStateValue(ItemAt(itemNumber))
    If IsObject(itemValue) Or IsNull(itemValue) Or IsArrayValue(itemValue) Then Exit Function
    If IsNumeric(itemValue) And IsNumeric(stateValue) And VarType(stateValue) <> vbString Then
        ItemNamesState = (CDbl(itemValue) = CDbl(stateValue))
    Else
        ItemNamesState = (StrComp(ValueWords(itemValue), ValueWords(stateValue), _
            vbTextCompare) = 0)
    End If
End Function

' Whether the control seeds the key it writes: every control that follows
' its key, and a check list or transfer list, which writes its joined
' list one way.
Private Function SeedsWritesTo() As Boolean
    If FollowsWritesTo() Then
        SeedsWritesTo = True
    ElseIf LenB(mWritesToKey) > 0 Then
        ' A cell-backed field seeds with its cell, as a float field does
        ' with its text, though it does not follow the key.
        SeedsWritesTo = (mKind = KIND_CHECKLIST Or mKind = KIND_TRANSFER _
            Or mKind = KIND_INPUT Or mKind = KIND_COMBO)
    End If
End Function

' A stepper's or slider's value stays inside SliderRange however it was
' set: a range narrowed under it, or a Value past its ends, which
' overflowed the face's whole number.
Private Sub HoldValueInRange()
    If mValue < mSliderMin Then mValue = mSliderMin
    If mValue > mSliderMax Then mValue = mSliderMax
End Sub

' A key with no value takes what the control shows, silently, as if the
' build had set it with SetStateDefault before any listener could care:
' a switch's True or False, a number, a picked date, a picked item's
' value or text, a field's text, or a list's joined checks or picks.
' Nothing picked, or an empty field, leaves the key unset. Controls
' bound to the key redraw with it.
Friend Sub SeedWritesTo(ByVal hostApp As ReDimUI)
    Dim seedValue As Variant
    Dim namedItem As Long
    Dim fieldWords As String

    If Not SeedsWritesTo() Then Exit Sub
    If hostApp.HasState(mWritesToKey) Then Exit Sub
    Select Case mKind
        Case KIND_CHECKLIST
            seedValue = CheckedJoined()
            If LenB(seedValue) = 0 Then Exit Sub
        Case KIND_TRANSFER
            If mChosenItems Is Nothing Then Exit Sub
            seedValue = JoinedText(mChosenItems, ", ", True)
            If LenB(seedValue) = 0 Then Exit Sub
        Case KIND_TOGGLE, KIND_TICKBOX, KIND_EXPANDER
            seedValue = mChecked
        Case KIND_STEPPER, KIND_SLIDEBAR
            ' The value the control shows, which a seed before the first
            ' draw would otherwise take from past the range.
            HoldValueInRange
            seedValue = mValue
        Case KIND_DATE
            If mValue = 0 Then Exit Sub
            seedValue = CDate(mValue)
        Case KIND_SELECT, KIND_RADIO, KIND_TABS
            namedItem = CLng(mValue)
            If mKind = KIND_TABS Then namedItem = ShownTab()
            If namedItem < 1 Or namedItem > ItemCount Then Exit Sub
            AssignVariant seedValue, ItemStateValue(ItemAt(namedItem))
        Case KIND_INPUT, KIND_COMBO
            ' Typing is not the field's value until it commits: a field
            ' being typed in seeds with the text it had when focus came.
            ' A cell-backed field's text is its cell's.
            fieldWords = FieldTextNow(hostApp.Sheet)
            If ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId) Then
                fieldWords = mFieldTextAtFocus
            End If
            If LenB(fieldWords) = 0 Then Exit Sub
            If mKind = KIND_COMBO And ExactItemMatch(fieldWords) > 0 Then
                AssignVariant seedValue, ItemStateValue(fieldWords)
            Else
                seedValue = fieldWords
            End If
    End Select
    hostApp.SeedState mWritesToKey, seedValue, Me
    mFollowPending = False
End Sub

Private Sub ResolveBindings(ByVal hostApp As ReDimUI)
    Dim bound As Variant
    Dim boundDay As Double
    Dim boundItem As Long
    Dim followed As Variant

    ' A control follows the key it writes: the key's value, when it has
    ' one, shows on the control once code writes the key or the app
    ' renders; a key with none takes the control's. A control's own
    ' setters change it until then, like any other programmatic change.
    If FollowsWritesTo() Then
        If Not hostApp.HasState(mWritesToKey) Then
            SeedWritesTo hostApp
            mFollowPending = False
        ElseIf mFollowPending Then
            ' A value the control cannot take yet stays pending, so a
            ' field takes it after the user leaves it, and a select once
            ' its item loads.
            AssignVariant followed, hostApp.State(mWritesToKey)
            If TakeStateValue(hostApp, followed) Then mFollowPending = False
        End If
    ElseIf SeedsWritesTo() Then
        SeedWritesTo hostApp
    End If
    If LenB(mBindTextKey) > 0 Then
        If hostApp.HasState(mBindTextKey) Then
            AssignVariant bound, hostApp.State(mBindTextKey)
            mText = FormatBoundText(bound)
        End If
    End If
    If mKind = KIND_TABLE Then ReadBoundFilters hostApp
    ' A BindValue on the key the control follows adds nothing: the follow
    ' has mapped and clamped the value already.
    If LenB(mBindValueKey) > 0 And Not FollowsWritesTo() Then
        If hostApp.HasState(mBindValueKey) Then
            AssignVariant bound, hostApp.State(mBindValueKey)
            If IsObject(bound) Or IsArrayValue(bound) Then
                ' Nothing a control shows.
            ElseIf mKind = KIND_DATE Then
                ' A Date is not numeric to VBA; a date picker takes either.
                If DayFromState(bound, boundDay) Then mValue = boundDay
            ElseIf mKind = KIND_TOGGLE Or mKind = KIND_TICKBOX Or mKind = KIND_EXPANDER Then
                ' A switch, a tick box, or an expander follows True or False.
                If VarType(bound) = vbBoolean Or IsNumeric(bound) Then
                    mChecked = CBool(bound)
                End If
            ElseIf mKind = KIND_SELECT Or mKind = KIND_RADIO Or mKind = KIND_TABS Then
                ' A number is a position; a text names an item by its text
                ' or its value, as the control writes it, so an item's
                ' value read back as text finds it. Numeric text that names
                ' no item is a position.
                boundItem = 0
                If VarType(bound) = vbString Then boundItem = ItemPositionOf(bound)
                If boundItem > 0 Then
                    mValue = boundItem
                ElseIf IsNumeric(bound) Then
                    mValue = CDbl(bound)
                End If
            ElseIf IsNumeric(bound) Then
                mValue = CDbl(bound)
            End If
        End If
    End If
    If LenB(mBindVisibleKey) > 0 Then
        If hostApp.HasState(mBindVisibleKey) Then
            AssignVariant bound, hostApp.State(mBindVisibleKey)
            If mTabShut Then
                mVisibleBeforeTab = StateFlag(bound) Xor mBindVisibleInvert
            Else
                mVisible = StateFlag(bound) Xor mBindVisibleInvert
            End If
        End If
    End If
    If LenB(mBindSourceKey) > 0 Then
        If hostApp.HasState(mBindSourceKey) Then
            AssignVariant bound, hostApp.State(mBindSourceKey)
            mImageSource = StateText(bound)
        End If
    End If
    If LenB(mBindEnabledKey) > 0 Then
        If hostApp.HasState(mBindEnabledKey) Then
            AssignVariant bound, hostApp.State(mBindEnabledKey)
            mEnabled = StateFlag(bound) Xor mBindEnabledInvert
        End If
    End If
End Sub

Private Function FormatBoundText(ByRef boundValue As Variant) As String
    If LenB(mBindTextFormat) = 0 Then
        FormatBoundText = StateText(boundValue)
    Else
        FormatBoundText = Replace(mBindTextFormat, "{0}", StateText(boundValue))
    End If
End Function

' A state value as the text a binding shows; Null, an object, or an
' array shows as nothing, as a record's empty field would.
Private Function StateText(ByRef stateValue As Variant) As String
    If IsObject(stateValue) Or IsArrayValue(stateValue) Then Exit Function
    If IsNull(stateValue) Then Exit Function
    ' An error value, as a lookup's #N/A written from its cell, shows as
    ' its cell does; CStr raised Type mismatch on every draw.
    StateText = ValueWords(stateValue)
End Function

' A state value as the True or False a binding follows: what CBool
' makes of it, text it cannot read as True when it holds anything, and
' Empty, Null, an object, or an array as False.
Private Function StateFlag(ByRef stateValue As Variant) As Boolean
    If IsObject(stateValue) Or IsArrayValue(stateValue) Then Exit Function
    If IsNull(stateValue) Or IsEmpty(stateValue) Then Exit Function
    On Error Resume Next
    StateFlag = CBool(stateValue)
    If Err.Number <> 0 Then
        StateFlag = (VarType(stateValue) = vbString And LenB(stateValue) > 0)
    End If
    Err.Clear
    On Error GoTo 0
End Function

' A control's rectangle: its stack's slot for it, or its own placement;
' then a stack lays its members out, which sizes it.
Private Sub ResolveGeometry(ByVal hostSheet As Worksheet, ByVal hostApp As ReDimUI)
    Dim stacked As Boolean

    If LenB(mStackId) > 0 Then stacked = PlaceInStack(hostSheet, hostApp)
    If Not stacked Then ResolvePlacement hostSheet, hostApp
    If mKind = KIND_STACK Then ArrangeStack
End Sub

' True when the control's stack placed it: at its slot, or where it stood
' while hidden. A stack that no longer exists places nothing.
Private Function PlaceInStack(ByVal hostSheet As Worksheet, ByVal hostApp As ReDimUI) As Boolean
    Dim stackValue As ReDimUI
    Dim slotLeft As Double
    Dim slotTop As Double
    Dim slotSpan As Double

    If Not hostApp.TryGetComponent(mStackId, stackValue) Then Exit Function
    stackValue.EnsureGeometryResolved hostSheet, hostApp
    If stackValue.StackSlot(mComponentId, slotLeft, slotTop, slotSpan) Then
        mLeft = slotLeft
        mTop = slotTop
        ' A stretching stack widens the member, which keeps its own width
        ' for when the stretch ends or it leaves the stack.
        If slotSpan > 0 Then
            If Not mStretched Then
                mOwnWidth = mWidth
                mStretched = True
            End If
            mWidth = slotSpan
        Else
            RestoreOwnWidth
        End If
    End If
    PlaceInStack = True
End Function

' A member a stack stretched takes back the width it was given.
Private Sub RestoreOwnWidth()
    If Not mStretched Then Exit Sub
    mWidth = mOwnWidth
    mStretched = False
End Sub

' The member of a stack being removed goes free, at the place the stack
' gave it: it shows again if the stack hid it, and a stack made later
' under the same name starts without it.
Friend Sub LeaveGoneStack(ByVal stackId As String)
    If StrComp(mStackId, stackId, vbTextCompare) <> 0 Then Exit Sub
    mStackId = vbNullString
    RestoreOwnWidth
    mAppliedFlowSig = vbNullString
    Touch
End Sub

Private Sub ResolvePlacement(ByVal hostSheet As Worksheet, ByVal hostApp As ReDimUI)
    Dim anchorRange As Range
    Dim relTarget As ReDimUI

    If mRelMode <> REL_NONE Then
        If Not hostApp.TryGetComponent(mRelTargetId, relTarget) Then
            RaiseError ERROR_NOT_FOUND, RelModeName(), _
                RelModeName() & " names '" & mRelTargetId & _
                "', which is not a component of this app."
        End If
        ' A target resolved since the last change stands where it is; one
        ' that is not resolves with the chain behind it.
        If Not relTarget.ResolvedIn(hostApp.GeometryPass) Then
            hostApp.ResolveChainTo hostSheet, relTarget
        End If
        If mRelMode = REL_BELOW Then
            mLeft = relTarget.BoundsLeft
            mTop = relTarget.BoundsTop + relTarget.BoundsHeight + mRelGap
        Else
            mLeft = relTarget.BoundsRight + mRelGap
            mTop = relTarget.BoundsTop
        End If
        Exit Sub
    End If
    If LenB(mAnchor) = 0 Then Exit Sub
    On Error GoTo BadAnchor
    Set anchorRange = hostSheet.Range(mAnchor)
    On Error GoTo 0
    mLeft = anchorRange.Left
    mTop = anchorRange.Top
    mWidth = anchorRange.Width
    mHeight = anchorRange.Height
    mGrowAdded = 0
    Exit Sub

BadAnchor:
    RaiseError ERROR_INVALID_ARGUMENT, "At", _
        "'" & mAnchor & "' is not a valid range on sheet '" & hostSheet.Name & "'."
End Sub

' The builder that set this control's placement against another: a
' circle that runs through a stack names InStack, where it said Below.
Private Function RelModeName() As String
    Select Case mRelMode
        Case REL_RIGHT_OF
            RelModeName = "RightOf"
        Case REL_BELOW
            RelModeName = "Below"
        Case Else
            RelModeName = "InStack"
    End Select
End Function

' Relative chains resolve the anchor's geometry first. The flag turns a
' circular chain into a clear error instead of infinite recursion.
Friend Sub EnsureGeometryResolved(ByVal hostSheet As Worksheet, ByVal hostApp As ReDimUI)
    Dim passAtStart As Long

    If mGeometryResolving Then
        RaiseError ERROR_INVALID_OPERATION, RelModeName(), _
            "its " & RelModeName() & " placement is circular."
    End If
    passAtStart = hostApp.GeometryPass
    mGeometryResolving = True
    On Error GoTo Unwind
    ResolveGeometry hostSheet, hostApp
    If mAutoGrowLines > 0 Or mGrowAdded <> 0 Then GrowToText hostSheet
    mGeometryResolving = False
    mResolvedPass = passAtStart
    Exit Sub

Unwind:
    Dim capturedNumber As Long
    Dim capturedSource As String
    Dim capturedDescription As String
    capturedNumber = Err.Number
    capturedSource = Err.Source
    capturedDescription = Err.Description
    mGeometryResolving = False
    mResolvedPass = 0
    Err.Raise capturedNumber, capturedSource, capturedDescription
End Sub

' Whether the control resolved its place in the app's geometry pass given,
' with nothing changed since.
Friend Function ResolvedIn(ByVal currentPass As Long) As Boolean
    ResolvedIn = (mResolvedPass <> 0 And mResolvedPass = currentPass)
End Function

Friend Property Get BoundsHeight() As Double
    BoundsHeight = mHeight
End Property

' The component this one is placed Below or RightOf, or "" for none.
Friend Property Get PlacedRelativeTo() As String
    If mRelMode <> REL_NONE Then PlacedRelativeTo = mRelTargetId
End Property

' AutoGrow: a multi-line float field's height follows the lines its text
' takes, never below the height it was given and never past the cap.
Private Sub GrowToText(ByVal hostSheet As Worksheet)
    Dim resolvedSize As Double
    Dim baseHeight As Double
    Dim neededHeight As Double
    Dim lineTotal As Long

    baseHeight = mHeight - mGrowAdded
    neededHeight = baseHeight
    If mAutoGrowLines > 0 And mMultiLine And IsFloatField() Then
        resolvedSize = mFontSize
        If resolvedSize <= 0 Then resolvedSize = OwnerApp.Theme.BaseFontSize
        lineTotal = WrappedLineCount(resolvedSize)
        If lineTotal > mAutoGrowLines Then lineTotal = mAutoGrowLines
        If lineTotal * FaceLineHeight(hostSheet, resolvedSize) + 6 > neededHeight Then
            neededHeight = lineTotal * FaceLineHeight(hostSheet, resolvedSize) + 6
        End If
    End If
    mGrowAdded = neededHeight - baseHeight
    mHeight = neededHeight
End Sub

' The lines the text takes at rest, where a line longer than the face
' holds wraps as Office wraps it, measured in the field's font less a
' sliver, so a count that errs adds a line rather than hiding one. The
' height counts them with focus too, though the editing face cuts a
' long line instead, so focus never resizes the field.
Private Function WrappedLineCount(ByVal resolvedSize As Double) As Long
    Dim textLines() As String
    Dim lineNo As Long
    Dim wrapRoom As Double
    Dim fontFace As String

    If LenB(mText) = 0 Then
        WrappedLineCount = 1
        Exit Function
    End If
    wrapRoom = mWidth - 6 - FaceMarginRight() - FACE_FIT_SLACK
    fontFace = OwnerApp.Theme.FontName
    textLines = Split(mText, vbLf)
    For lineNo = LBound(textLines) To UBound(textLines)
        WrappedLineCount = WrappedLineCount + _
            WrapLineCount(textLines(lineNo), wrapRoom, fontFace, resolvedSize)
    Next lineNo
End Function

' The lines one line of text takes wrapped to a width: each breaks after
' the last space or hyphen that lets it fit, the spaces there hanging
' past the edge, or inside a word too long for a line of its own.
Private Function WrapLineCount( _
    ByVal lineText As String, _
    ByVal wrapRoom As Double, _
    ByVal fontFace As String, _
    ByVal resolvedSize As Double _
) As Long
    Dim lineStart As Long
    Dim lowMark As Long
    Dim highMark As Long
    Dim midMark As Long
    Dim breakAt As Long
    Dim scanAt As Long

    WrapLineCount = 1
    lineStart = 1
    Do While WordsWidth(RTrim$(Mid$(lineText, lineStart)), fontFace, resolvedSize, _
        mFontBold) > wrapRoom
        ' The longest stretch from the line's start that fits; a line
        ' always takes at least one character.
        lowMark = lineStart
        highMark = Len(lineText)
        Do While lowMark < highMark
            midMark = (lowMark + highMark + 1) \ 2
            If WordsWidth(RTrim$(Mid$(lineText, lineStart, midMark - lineStart + 1)), fontFace, _
                resolvedSize, mFontBold) <= wrapRoom Then
                lowMark = midMark
            Else
                highMark = midMark - 1
            End If
        Loop
        breakAt = lowMark
        If Mid$(lineText, lowMark + 1, 1) <> " " Then
            For scanAt = lowMark To lineStart Step -1
                If InStr(" -", Mid$(lineText, scanAt, 1)) > 0 Then
                    breakAt = scanAt
                    Exit For
                End If
            Next scanAt
        End If
        lineStart = breakAt + 1
        Do While Mid$(lineText, lineStart, 1) = " "
            lineStart = lineStart + 1
        Loop
        WrapLineCount = WrapLineCount + 1
    Loop
End Function

Private Function EnsureShape(ByVal hostSheet As Worksheet) As Shape
    Dim mainShape As Shape
    Dim hostApp As ReDimUI

    Set hostApp = OwnerApp
    Set mainShape = hostApp.DrawnShape(hostSheet, ShapeName)
    If Not mainShape Is Nothing Then
        ' An adopted shape from an earlier framework version can carry the
        ' wrong geometry type; rebuild it rather than styling the wrong form.
        If mKind = KIND_SPINNER Then
            If mainShape.AutoShapeType <> msoShapeBlockArc Then
                mainShape.Delete
                Set mainShape = Nothing
            End If
        End If
    End If
    If mainShape Is Nothing Then
        Set mainShape = CreateShapeForKind(hostSheet)
        mainShape.Name = ShapeName
        hostApp.NoteShapeDrawn ShapeName
        mAppliedValid = False
        mThemeOnly = False
        ForgetPartSignatures
    End If
    Set EnsureShape = mainShape
End Function

Private Function CreateShapeForKind(ByVal hostSheet As Worksheet) As Shape
    Dim mainShape As Shape

    Select Case mKind
        Case KIND_BUTTON
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, mWidth, mHeight)
            mainShape.Adjustments(1) = 0.25
        Case KIND_LABEL
            Set mainShape = hostSheet.Shapes.AddTextbox( _
                msoTextOrientationHorizontal, mLeft, mTop, mWidth, mHeight)
        Case KIND_CARD, KIND_IMAGE
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, mWidth, mHeight)
            mainShape.Adjustments(1) = 0.08
        Case KIND_SPINNER
            ' A block arc is a filled ring segment concentric with its
            ' bounding box, so rotation stays visually circular. A plain
            ' arc's path center is off the box center and wobbles.
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeBlockArc, mLeft, mTop, mWidth, mHeight)
            On Error Resume Next
            mainShape.Adjustments(1) = 0
            mainShape.Adjustments(2) = 290
            mainShape.Adjustments(3) = 0.34
            On Error GoTo 0
        Case KIND_TOGGLE
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, mWidth, mHeight)
            mainShape.Adjustments(1) = 0.5
        Case KIND_TOAST
            ' Born at the entrance position, so the first paint cannot
            ' flash the shape at its settled slot before the offset lands.
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop + mSlideRemaining, _
                mWidth, mHeight)
            mainShape.Adjustments(1) = 0.2
        Case KIND_SELECT, KIND_DATE, KIND_STEPPER, KIND_INPUT, KIND_COMBO
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, mWidth, mHeight)
            mainShape.Adjustments(1) = 0.15
        Case KIND_TICKBOX, KIND_CHECKLIST
            ' A check list's main shape is its first row's box; extras own
            ' its geometry.
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, 14, 14)
            mainShape.Adjustments(1) = 0.2
        Case KIND_RADIO
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeOval, mLeft, mTop, 14, 14)
        Case KIND_SLIDEBAR
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, mWidth, 6)
            mainShape.Adjustments(1) = 0.5
        Case KIND_TRANSFER
            ' The main shape is the left panel; extras own its geometry.
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, 100, 100)
            mainShape.Adjustments(1) = 0.08
        Case KIND_SKELETON
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, mWidth, mHeight)
            mainShape.Adjustments(1) = 0.1
        Case KIND_BADGE
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, BadgeSpan(), mHeight)
            mainShape.Adjustments(1) = 0.5
        Case KIND_STACK
            ' Behind the controls it holds, whenever it was made, and over
            ' the stacks it is in, which go back behind it.
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRectangle, mLeft, mTop, IIf(mWidth > 0, mWidth, 1), _
                IIf(mHeight > 0, mHeight, 1))
            mainShape.ZOrder msoSendToBack
            If LenB(mStackId) > 0 Then OwnerApp.SendStacksBack mStackId
        Case KIND_TABS
            ' The rule along the strip's foot; the tabs are parts.
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRectangle, mLeft, mTop + mHeight - 1, mWidth, 1)
        Case KIND_EXPANDER
            ' A header whose hover fill rounds its corners.
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRoundedRectangle, mLeft, mTop, mWidth, mHeight)
        Case Else
            Set mainShape = hostSheet.Shapes.AddShape( _
                msoShapeRectangle, mLeft, mTop, mWidth, mHeight)
    End Select
    mainShape.Placement = xlFreeFloating
    Set CreateShapeForKind = mainShape
End Function

' Gives a part the rounded corners of a list row or hover fill, a radius
' of ROW_CORNER points on a part partHeight tall. A plain rectangle left
' by a build before rounded rows turns rounded here.
Private Sub RoundCorners(ByVal partShape As Shape, ByVal partHeight As Double)
    If partShape.AutoShapeType <> msoShapeRoundedRectangle Then
        partShape.AutoShapeType = msoShapeRoundedRectangle
    End If
    If partHeight > 0 Then partShape.Adjustments(1) = ROW_CORNER / partHeight
End Sub

' A float field's corner: a share of its shorter side on one line, and
' MULTILINE_CORNER points on several, whatever the field's height.
Private Sub HoldFieldCorner(ByVal faceShape As Shape)
    Dim shortSide As Double

    shortSide = faceShape.Width
    If faceShape.Height < shortSide Then shortSide = faceShape.Height
    If shortSide <= 0 Then Exit Sub
    On Error Resume Next
    If mMultiLine Then
        faceShape.Adjustments(1) = MULTILINE_CORNER / shortSide
    Else
        faceShape.Adjustments(1) = 0.15
    End If
    On Error GoTo 0
End Sub

' A part's place: left, top, width, and height, written in that order.
Private Sub PlacePart( _
    ByVal partShape As Shape, _
    ByVal partLeft As Double, _
    ByVal partTop As Double, _
    ByVal partWidth As Double, _
    ByVal partHeight As Double _
)
    partShape.Left = partLeft
    partShape.Top = partTop
    partShape.Width = partWidth
    partShape.Height = partHeight
End Sub

' A part shown or hidden, taking the clicks its control takes.
Private Sub ShowPart(ByVal partShape As Shape, ByVal visibleState As MsoTriState)
    partShape.Visible = visibleState
    partShape.OnAction = mAppliedOnAction
End Sub

' A part filled with one color, or clear for a fill of -1: with no edge,
' or edged in edgeRgb at edgeWeight points.
Private Sub PaintPart( _
    ByVal partShape As Shape, _
    ByVal fillRgb As Long, _
    Optional ByVal edgeRgb As Long = -1, _
    Optional ByVal edgeWeight As Single = 1 _
)
    partShape.Fill.Visible = BoolToMso(fillRgb >= 0)
    If fillRgb >= 0 Then partShape.Fill.ForeColor.RGB = fillRgb
    If edgeRgb < 0 Then
        partShape.Line.Visible = msoFalse
    Else
        partShape.Line.Visible = msoTrue
        partShape.Line.ForeColor.RGB = edgeRgb
        partShape.Line.Weight = edgeWeight
    End If
End Sub

' The named part, created when missing; wasCreated says which, so a row
' updater that writes only what changed knows to style a fresh shape.
Private Function EnsurePartShape( _
    ByVal hostSheet As Worksheet, _
    ByVal partName As String, _
    ByVal shapeType As MsoAutoShapeType, _
    Optional ByRef wasCreated As Boolean _
) As Shape
    Dim partShape As Shape
    Dim partShapeName As String
    Dim hostApp As ReDimUI

    partShapeName = ShapeName & PART_SEPARATOR & partName
    Set hostApp = OwnerApp
    Set partShape = hostApp.DrawnShape(hostSheet, partShapeName)
    wasCreated = (partShape Is Nothing)
    If wasCreated Then
        Set partShape = hostSheet.Shapes.AddShape(shapeType, mLeft, mTop, 8, 8)
        partShape.Name = partShapeName
        partShape.Placement = xlFreeFloating
        partShape.Line.Visible = msoFalse
        hostApp.NoteShapeDrawn partShapeName
    End If
    Set EnsurePartShape = partShape
End Function

' A new part made as a copy of a part already drawn in the look it needs:
' the copy carries the size, fill, border, margins, tab stops, font, and
' click, for a fraction of writing them. Nothing when a shape by that name
' exists, so the caller draws that one in full, or when the copy fails. A
' sheet protected by its host refuses copies, and its parts draw in full.
Private Function CopyPartShape( _
    ByVal hostSheet As Worksheet, _
    ByVal templateShape As Shape, _
    ByVal partName As String _
) As Shape
    Dim partShape As Shape
    Dim partShapeName As String
    Dim hostApp As ReDimUI
    Dim protectionLifted As Boolean

    partShapeName = ShapeName & PART_SEPARATOR & partName
    Set hostApp = OwnerApp
    If Not hostApp.DrawnShape(hostSheet, partShapeName) Is Nothing Then Exit Function
    If hostSheet.ProtectDrawingObjects Then
        protectionLifted = hostApp.LiftSurfaceProtection()
        If Not protectionLifted Then Exit Function
    End If
    On Error Resume Next
    Set partShape = templateShape.Duplicate
    On Error GoTo 0
    If protectionLifted Then hostApp.RestoreSurfaceProtection
    If partShape Is Nothing Then Exit Function
    partShape.Name = partShapeName
    hostApp.NoteShapeDrawn partShapeName
    Set CopyPartShape = partShape
End Function

' Deletes a part that may exist. One this app never drew on a sheet that
' held none of its shapes cannot, and looking for it would cost a miss.
' A part deleted here is surely absent again, so a list or calendar that
' opens anew draws its parts without a lookup that could only miss.
Private Sub DropPart(ByVal hostSheet As Worksheet, ByVal partName As String)
    Dim partShapeName As String
    Dim hostApp As ReDimUI

    partShapeName = ShapeName & PART_SEPARATOR & partName
    Set hostApp = OwnerApp
    If hostApp.ShapeSurelyAbsent(partShapeName) Then Exit Sub
    On Error Resume Next
    hostSheet.Shapes(partShapeName).Delete
    If Err.Number = 0 Then hostApp.NoteShapeDropped partShapeName
    On Error GoTo 0
End Sub

Private Function IsCompositeDrawnKind() As Boolean
    IsCompositeDrawnKind = (mKind = KIND_TICKBOX Or mKind = KIND_RADIO _
        Or mKind = KIND_STEPPER Or mKind = KIND_SLIDEBAR _
        Or mKind = KIND_TRANSFER Or mKind = KIND_CHECKLIST _
        Or mKind = KIND_TABS)
End Function

' Geometry diffs against the shape's actual position rather than a cache, so
' a shape moved by hand (Ctrl+drag) snaps back to its declared rectangle on
' the next render. Composite drawn kinds own their geometry in extras: the
' main shape is one piece of several, not the declared rectangle.
Private Sub ApplyGeometry(ByVal mainShape As Shape)
    Dim sizeMoved As Boolean

    If IsCompositeDrawnKind() Then Exit Sub
    If Abs(mainShape.Left - mLeft) > 0.01 Then mainShape.Left = mLeft
    If Abs(mainShape.Top - mTop) > 0.01 Then mainShape.Top = mTop
    If mKind = KIND_BADGE Then
        If Abs(mainShape.Width - BadgeSpan()) > 0.01 Then mainShape.Width = BadgeSpan()
    ElseIf Abs(mainShape.Width - mWidth) > 0.01 Then
        mainShape.Width = mWidth
        sizeMoved = True
    End If
    If Abs(mainShape.Height - mHeight) > 0.01 Then
        mainShape.Height = mHeight
        sizeMoved = True
    End If
    If sizeMoved And mMultiLine And IsFloatField() Then HoldFieldCorner mainShape
    If (Not mAppliedValid And Not mThemeOnly) Or mAppliedVisible <> mVisible Then
        mainShape.Visible = BoolToMso(mVisible)
        mAppliedVisible = mVisible
    End If
End Sub

Private Sub ApplyStyle(ByVal mainShape As Shape, ByVal themeValue As ReDimUI)
    Dim resolvedFill As Long

    If IsCompositeDrawnKind() Then Exit Sub
    resolvedFill = ResolveFill(themeValue)
    Select Case mKind
        Case KIND_LABEL, KIND_SPARKLINE
            If Not mAppliedValid Then
                mainShape.Fill.Visible = msoFalse
                mainShape.Line.Visible = msoFalse
            End If
        Case KIND_SPINNER
            If Not mAppliedValid Or mAppliedFill <> resolvedFill Then
                PaintPart mainShape, ResolveSpinnerColor(themeValue)
                mAppliedFill = resolvedFill
            End If
        Case KIND_STACK
            ' A stack is clear unless given a fill, and has no edge.
            If Not mAppliedValid Or mAppliedFill <> mFillColor Then
                mainShape.Fill.Visible = BoolToMso(mFillColor >= 0)
                If mFillColor >= 0 Then mainShape.Fill.ForeColor.RGB = mFillColor
                mainShape.Line.Visible = msoFalse
                mAppliedFill = mFillColor
            End If
        Case KIND_EXPANDER
            ' A header row, clear until the pointer tints it.
            resolvedFill = PointerTint(themeValue.SurfaceColor, themeValue.OnSurfaceColor)
            If resolvedFill = themeValue.SurfaceColor Then resolvedFill = -1
            If Not mAppliedValid Then RoundCorners mainShape, mHeight
            If Not mAppliedValid Or mAppliedFill <> resolvedFill Then
                mainShape.Fill.Visible = BoolToMso(resolvedFill >= 0)
                If resolvedFill >= 0 Then mainShape.Fill.ForeColor.RGB = resolvedFill
                mainShape.Line.Visible = msoFalse
                mAppliedFill = resolvedFill
            End If
        Case KIND_BADGE
            If Not mAppliedValid Or mAppliedFill <> resolvedFill Then
                ' A surface-filled pill takes an edge, as a Secondary
                ' button does: on the canvas or a card only its words showed.
                If mStyleVariant = VARIANT_SECONDARY And mEnabled And Not mBusy Then
                    PaintPart mainShape, resolvedFill, themeValue.BorderColor, 1
                Else
                    PaintPart mainShape, resolvedFill
                End If
                mAppliedFill = resolvedFill
            End If
        Case KIND_CARD, KIND_TOAST, KIND_TABLE
            If Not mAppliedValid Or mAppliedFill <> ResolveSurfaceFill(themeValue) Then
                PaintPart mainShape, ResolveSurfaceFill(themeValue), themeValue.BorderColor, 1
                mAppliedFill = ResolveSurfaceFill(themeValue)
            End If
        Case KIND_PROGRESS
            If Not mAppliedValid Or mAppliedFill <> themeValue.MutedColor Then
                PaintPart mainShape, themeValue.MutedColor
                mAppliedFill = themeValue.MutedColor
            End If
        Case KIND_TOGGLE
            resolvedFill = PointerTint(ResolveToggleFill(themeValue), _
                IIf(mChecked, themeValue.OnPrimaryColor, themeValue.OnSurfaceColor))
            If Not mAppliedValid Or mAppliedFill <> resolvedFill Then
                PaintPart mainShape, resolvedFill
                mAppliedFill = resolvedFill
            End If
        Case KIND_IMAGE
            ApplyImageFill mainShape, themeValue
        Case KIND_SKELETON
            ' With lines the bars carry the pulse and the block is clear.
            If mSkeletonLines > 0 Then
                resolvedFill = -1
            Else
                resolvedFill = SkeletonFill(themeValue)
            End If
            If Not mAppliedValid Or mAppliedFill <> resolvedFill Then
                mainShape.Fill.Visible = BoolToMso(resolvedFill >= 0)
                If resolvedFill >= 0 Then mainShape.Fill.ForeColor.RGB = resolvedFill
                mainShape.Line.Visible = msoFalse
                mAppliedFill = resolvedFill
            End If
        Case KIND_INPUT, KIND_COMBO
            ' Shapes adopted from builds older than 0.9.1 are square;
            ' coerce them to the rounded profile the family shares.
            If Not mAppliedValid Then
                If mainShape.AutoShapeType <> msoShapeRoundedRectangle Then
                    mainShape.AutoShapeType = msoShapeRoundedRectangle
                    mainShape.Adjustments(1) = 0.15
                End If
            End If
            If IsFloatField() Then
                ' Float fields are their own editor: surface fill so the
                ' face takes clicks, accent border while focused. Diffed
                ' so a keystroke repaint costs no style writes at all.
                Dim ringOn As Boolean
                Dim errorOn As Boolean
                ringOn = ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId)
                errorOn = LenB(ShownError()) > 0
                resolvedFill = PointerTint(ResolveSurfaceFill(themeValue), _
                    themeValue.OnSurfaceColor)
                If Not mAppliedValid _
                    Or mAppliedFill <> resolvedFill _
                    Or mAppliedFocusRing <> ringOn _
                    Or mAppliedErrorBorder <> errorOn Then
                    mainShape.Fill.Visible = msoTrue
                    mainShape.Fill.ForeColor.RGB = resolvedFill
                    mainShape.Line.Visible = msoTrue
                    mAppliedErrorBorder = errorOn
                    If errorOn Then
                        mainShape.Line.ForeColor.RGB = themeValue.DangerColor
                        mainShape.Line.Weight = 1.5
                    ElseIf ringOn Then
                        mainShape.Line.ForeColor.RGB = themeValue.PrimaryColor
                        mainShape.Line.Weight = 1.5
                    Else
                        mainShape.Line.ForeColor.RGB = themeValue.BorderColor
                        mainShape.Line.Weight = 1
                    End If
                    mAppliedFill = resolvedFill
                    mAppliedFocusRing = ringOn
                End If
            ElseIf Not mAppliedValid Or mAppliedFill <> themeValue.BorderColor Then
                mainShape.Fill.Visible = msoFalse
                mainShape.Line.Visible = msoTrue
                mainShape.Line.ForeColor.RGB = themeValue.BorderColor
                mainShape.Line.Weight = 1
                mAppliedFill = themeValue.BorderColor
            End If
        Case KIND_SELECT, KIND_DATE
            ' A menu's face is a button in its variant's colors.
            If mIsMenu Then
                resolvedFill = PointerTint(ResolveFill(themeValue), ResolveTextColor(themeValue))
            Else
                resolvedFill = PointerTint(ResolveSurfaceFill(themeValue), _
                    themeValue.OnSurfaceColor)
            End If
            If Not mAppliedValid Or mAppliedFill <> resolvedFill Then
                PaintPart mainShape, resolvedFill, themeValue.BorderColor, 1
                mAppliedFill = resolvedFill
            End If
        Case KIND_OVERLAY
            If Not mAppliedValid Then
                mainShape.Fill.Visible = msoTrue
                mainShape.Fill.ForeColor.RGB = RGB(0, 0, 0)
                mainShape.Fill.Transparency = 0.45
                mainShape.Line.Visible = msoFalse
            End If
        Case Else
            resolvedFill = PointerTint(resolvedFill, ResolveTextColor(themeValue))
            If Not mAppliedValid Or mAppliedFill <> resolvedFill Then
                mainShape.Fill.Visible = msoTrue
                mainShape.Fill.ForeColor.RGB = resolvedFill
                ' Surface-filled buttons need an outline or they vanish
                ' against cards and the canvas.
                If mStyleVariant = VARIANT_SECONDARY And mEnabled And Not mBusy Then
                    mainShape.Line.Visible = msoTrue
                    mainShape.Line.ForeColor.RGB = themeValue.BorderColor
                    mainShape.Line.Weight = 1
                Else
                    mainShape.Line.Visible = msoFalse
                End If
                mAppliedFill = resolvedFill
            End If
    End Select
End Sub

Private Function ResolveSurfaceFill(ByVal themeValue As ReDimUI) As Long
    If mFillColor >= 0 Then
        ResolveSurfaceFill = mFillColor
    Else
        ResolveSurfaceFill = themeValue.SurfaceColor
    End If
End Function

Private Function ResolveToggleFill(ByVal themeValue As ReDimUI) As Long
    If mChecked Then
        ResolveToggleFill = themeValue.PrimaryColor
    Else
        ResolveToggleFill = themeValue.MutedColor
    End If
End Function

' Paints the picture fill, loading the file only when the source path
' changed. A missing or unloadable source renders a themed placeholder,
' except while the shape carries the picture that same source drew, or
' one saved with the workbook that this session has not replaced: a
' saved picture outlives its source file by design, but a new source,
' or none, never shows the last one's picture.
Private Sub ApplyImageFill(ByVal mainShape As Shape, ByVal themeValue As ReDimUI)
    Dim resolvedSource As String
    Dim loaded As Boolean
    Dim placeholderKey As String

    resolvedSource = mImageSource
    If LenB(resolvedSource) > 0 Then
        If FileExistsSafe(resolvedSource) Then
            If mAppliedImageSource = resolvedSource Then Exit Sub
            On Error Resume Next
            Err.Clear
            mainShape.Fill.Visible = msoTrue
            mainShape.Fill.UserPicture resolvedSource
            loaded = (Err.Number = 0)
            On Error GoTo 0
            If loaded Then
                mainShape.Line.Visible = msoFalse
                StyleGlyphText mainShape, vbNullString, _
                    themeValue.OnMutedColor, themeValue.BaseFontSize, _
                    themeValue
                mAppliedImageSource = resolvedSource
                Exit Sub
            End If
        End If
    End If
    If mainShape.Fill.Type = msoFillPicture Then
        If LenB(mAppliedImageSource) = 0 Or mAppliedImageSource = resolvedSource Then
            mAppliedImageSource = resolvedSource
            Exit Sub
        End If
    End If
    ' The placeholder is keyed to the look it drew with, so a theme swap
    ' repaints it.
    placeholderKey = IMAGE_MISSING & PartsState(themeValue)
    If mAppliedImageSource = placeholderKey Then Exit Sub
    mainShape.Fill.Visible = msoTrue
    mainShape.Fill.Solid
    PaintPart mainShape, themeValue.MutedColor, themeValue.BorderColor, 1
    StyleGlyphText mainShape, Phrase(UI_IMAGE_NOT_FOUND), themeValue.OnMutedColor, _
        themeValue.BaseFontSize - 2, themeValue
    mAppliedImageSource = placeholderKey
End Sub

' Whether a file is there, read with GetAttr, which leaves alone a Dir
' loop the caller may be walking.
Private Function FileExistsSafe(ByVal candidatePath As String) As Boolean
    Dim fileFlags As Long

    On Error Resume Next
    fileFlags = GetAttr(candidatePath)
    FileExistsSafe = (Err.Number = 0) And ((fileFlags And vbDirectory) = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Function ResolveFill(ByVal themeValue As ReDimUI) As Long
    If Not mEnabled Or mBusy Then
        ResolveFill = themeValue.MutedColor
        Exit Function
    End If
    If mFillColor >= 0 Then
        ResolveFill = mFillColor
        Exit Function
    End If
    Select Case mStyleVariant
        Case VARIANT_PRIMARY
            ResolveFill = themeValue.PrimaryColor
        Case VARIANT_SECONDARY
            ResolveFill = themeValue.SurfaceColor
        Case VARIANT_SUCCESS
            ResolveFill = themeValue.SuccessColor
        Case VARIANT_DANGER
            ResolveFill = themeValue.DangerColor
        Case VARIANT_WARNING
            ResolveFill = themeValue.WarningColor
        Case Else
            If mKind = KIND_CARD Then
                ResolveFill = themeValue.SurfaceColor
            Else
                ResolveFill = themeValue.MutedColor
            End If
    End Select
End Function

Private Function ResolveTextColor(ByVal themeValue As ReDimUI) As Long
    If Not mEnabled Or mBusy Then
        ResolveTextColor = themeValue.OnMutedColor
        Exit Function
    End If
    If mTextColor >= 0 Then
        ResolveTextColor = mTextColor
        Exit Function
    End If
    ' A menu's face inks like a button's.
    If mIsMenu Then
        If mStyleVariant = VARIANT_SECONDARY Or mStyleVariant = VARIANT_NEUTRAL Then
            ResolveTextColor = themeValue.OnSurfaceColor
        Else
            ResolveTextColor = themeValue.OnPrimaryColor
        End If
        Exit Function
    End If
    ' A date picker's placeholder reads muted, as a field's does.
    If mKind = KIND_DATE And mValue = 0 Then
        ResolveTextColor = themeValue.OnMutedColor
        Exit Function
    End If
    Select Case mKind
        Case KIND_LABEL, KIND_CARD, KIND_SELECT, KIND_TOAST, _
            KIND_INPUT, KIND_COMBO, KIND_DATE, KIND_EXPANDER
            ' Surface-filled kinds read in surface ink regardless of variant;
            ' the variant fall-through below is for filled buttons only.
            ' Float fields especially: their implicit variant is primary,
            ' which would put the primary's white ink on the surface fill
            ' and render typed text and the caret invisible.
            ResolveTextColor = themeValue.OnSurfaceColor
        Case Else
            Select Case mStyleVariant
                Case VARIANT_SECONDARY, VARIANT_NEUTRAL
                    ResolveTextColor = themeValue.OnSurfaceColor
                Case Else
                    ResolveTextColor = themeValue.OnPrimaryColor
            End Select
    End Select
End Function

Private Function ResolveText() As String
    Dim busyWords As String

    If mBusy And mKind = KIND_BUTTON Then
        If mBusyTextGiven Then
            busyWords = mBusyText
        Else
            busyWords = Phrase(UI_WORKING)
        End If
        If LenB(busyWords) > 0 Then
            ResolveText = busyWords
            Exit Function
        End If
    End If
    If mKind = KIND_SELECT Then
        ' An open list being filtered shows the letters typed.
        If mSelectOpen And LenB(mSelectFilter) > 0 Then
            ResolveText = mSelectFilter
            Exit Function
        End If
        ResolveText = ItemAt(CLng(mValue))
        If LenB(ResolveText) = 0 Then ResolveText = mText
        Exit Function
    End If
    If mKind = KIND_DATE Then
        If mValue = 0 Then
            ResolveText = mText
        ElseIf LenB(mDateFormat) > 0 Then
            ResolveText = Format$(CDate(mValue), mDateFormat)
        Else
            ResolveText = FormatDateTime(CDate(mValue), vbShortDate)
        End If
        Exit Function
    End If
    If mKind = KIND_TOAST Then
        If LenB(ToastIcon()) > 0 Then
            ResolveText = ToastIcon() & vbTab & mText
            Exit Function
        End If
    End If
    ResolveText = mText
End Function

' The viewport of the buffer that fits the field, always containing the
' caret: the caret's hard line renders with a horizontal window around
' the caret, neighboring lines fill the remaining rows (truncated with
' an ellipsis when long, so no line wraps), and ellipses at the edges
' mark trimmed content above and below. Each line is measured in the
' field's font to fit the width, where a width per character stops
' ordinary text short of the edge and lets wide letters wrap, and the
' rows count at the line height Office gives the font.
' The focused field's face: the text with the insertion bar at the
' caret (a space while the blink is off, so nothing shifts), windowed
' to what fits, with ellipses marking what is cut: the lines around the
' caret, and a long caret line trimmed around the caret. Fills mFaceMap,
' which selection painting and click-to-caret read.
Private Function BuildFace( _
    ByVal hostSheet As Worksheet, _
    ByVal resolvedSize As Double, _
    Optional ByVal ghostText As String _
) As String
    Dim rendered As String
    Dim renderMap() As Long
    Dim caretRender As Long
    Dim idx As Long
    Dim maxLines As Long
    Dim lineStarts() As Long
    Dim lineEnds() As Long
    Dim lineTotal As Long
    Dim segmentStart As Long
    Dim caretLine As Long
    Dim firstLine As Long
    Dim lastLine As Long
    Dim lineNumber As Long
    Dim lineLength As Long
    Dim windowStart As Long
    Dim windowEnd As Long
    Dim caretAt As Long
    Dim faceRoom As Double
    Dim lineRoom As Double
    Dim markRoom As Double
    Dim fontFace As String
    Dim faceText As String

    If mCaretPos > Len(mText) Then mCaretPos = Len(mText)
    If mSelAnchor < 0 Or mSelAnchor > Len(mText) Then mSelAnchor = mCaretPos
    caretRender = mCaretPos + 1
    ' Completion letters follow the text and map to -1.
    ' A masked field renders a dot for each character, one for one, so
    ' the caret and the face map line up with the text beneath. The face
    ' is fitted with the bar in place whether the blink shows it or not: a
    ' space is wider, and fitting with it moved the window each blink.
    If mMasked Then
        rendered = String$(mCaretPos, ChrW(8226)) & "|" & _
            String$(Len(mText) - mCaretPos, ChrW(8226)) & ghostText
    Else
        rendered = Left$(mText, mCaretPos) & "|" & Mid$(mText, mCaretPos + 1) & ghostText
    End If
    ReDim renderMap(1 To Len(rendered))
    For idx = 1 To Len(rendered)
        If idx < caretRender Then
            renderMap(idx) = idx
        ElseIf idx > Len(mText) + 1 Then
            renderMap(idx) = -1
        ElseIf idx > caretRender Then
            renderMap(idx) = idx - 1
        End If
    Next idx
    ' The room a face line has: the field between its margins, less a
    ' sliver where the measure and Office's layout may part.
    faceRoom = mWidth - 6 - FaceMarginRight() - FACE_FIT_SLACK
    fontFace = OwnerApp.Theme.FontName
    ' Line spans of the rendered text, line breaks excluded.
    segmentStart = 1
    For idx = 1 To Len(rendered) + 1
        If idx > Len(rendered) Or Mid$(rendered, idx, 1) = vbLf Then
            lineTotal = lineTotal + 1
            ReDim Preserve lineStarts(1 To lineTotal)
            ReDim Preserve lineEnds(1 To lineTotal)
            lineStarts(lineTotal) = segmentStart
            lineEnds(lineTotal) = idx - 1
            If caretRender >= segmentStart And caretRender <= idx - 1 Then
                caretLine = lineTotal
            End If
            segmentStart = idx + 1
        End If
    Next idx
    If caretLine = 0 Then caretLine = lineTotal
    firstLine = 1
    lastLine = lineTotal
    If mMultiLine Then
        maxLines = Int((mHeight - 6) / FaceLineHeight(hostSheet, resolvedSize) + 0.001)
        If maxLines < 1 Then maxLines = 1
        firstLine = caretLine - maxLines + 1
        If firstLine < 1 Then firstLine = 1
        lastLine = firstLine + maxLines - 1
        If lastLine > lineTotal Then lastLine = lineTotal
    End If
    mFaceLength = 0
    mGhostFaceStart = 0
    mGhostFaceLength = 0
    ReDim mFaceMap(1 To Len(rendered) + 2 * lineTotal + 2)
    ' The marks for lines cut above and below sit on the first and last
    ' lines shown, which leave room for them: a line fitted to the whole
    ' room wrapped with its mark, and Office left out the caret's line.
    If firstLine > 1 Or lastLine < lineTotal Then
        markRoom = WordsWidth(ChrW(8230), fontFace, resolvedSize, mFontBold)
    End If
    If firstLine > 1 Then AppendFace faceText, ChrW(8230), 0
    For lineNumber = firstLine To lastLine
        If lineNumber > firstLine Then
            AppendFace faceText, vbLf, renderMap(lineStarts(lineNumber) - 1)
        End If
        lineLength = lineEnds(lineNumber) - lineStarts(lineNumber) + 1
        caretAt = 0
        If lineNumber = caretLine Then caretAt = caretRender - lineStarts(lineNumber) + 1
        lineRoom = faceRoom
        If lineNumber = firstLine And firstLine > 1 Then lineRoom = lineRoom - markRoom
        If lineNumber = lastLine And lastLine < lineTotal Then lineRoom = lineRoom - markRoom
        FitFaceWindow Mid$(rendered, lineStarts(lineNumber), lineLength), caretAt, lineRoom, _
            fontFace, resolvedSize, windowStart, windowEnd
        If windowStart > 1 Then AppendFace faceText, ChrW(8230), 0
        For idx = lineStarts(lineNumber) + windowStart - 1 To lineStarts(lineNumber) + windowEnd - 1
            If idx = caretRender And Not mCaretOn Then
                AppendFace faceText, " ", renderMap(idx)
            Else
                AppendFace faceText, Mid$(rendered, idx, 1), renderMap(idx)
            End If
        Next idx
        If windowEnd < lineLength Then AppendFace faceText, ChrW(8230), 0
    Next lineNumber
    If lastLine < lineTotal Then AppendFace faceText, ChrW(8230), 0
    ' An empty field keeps its placeholder, after the bar.
    If LenB(mText) = 0 And LenB(mPlaceholder) > 0 Then
        For idx = 1 To Len(mPlaceholder)
            AppendFace faceText, Mid$(mPlaceholder, idx, 1), 0
        Next idx
    End If
    BuildFace = faceText
End Function

Private Sub AppendFace(ByRef faceText As String, ByVal faceChar As String, ByVal textIndex As Long)
    faceText = faceText & faceChar
    mFaceLength = mFaceLength + 1
    If mFaceLength > UBound(mFaceMap) Then
        ReDim Preserve mFaceMap(1 To mFaceLength + 8)
    End If
    ' Completion letters show no text character; the face notes where
    ' they run, for their muted ink.
    If textIndex < 0 Then
        If mGhostFaceLength = 0 Then mGhostFaceStart = mFaceLength
        mGhostFaceLength = mGhostFaceLength + 1
        textIndex = 0
    End If
    mFaceMap(mFaceLength) = textIndex
End Sub

' The stretch of a focused face's line the face shows, as its first and
' last characters: all of it when it fits; otherwise, on the caret's
' line (caretAt its place there), a stretch that ends a character past
' the caret and reaches as far left as fits, then, when it reaches the
' line's start, as far right; on another line, as much of its start as
' fits before an ellipsis.
Private Sub FitFaceWindow( _
    ByVal lineText As String, _
    ByVal caretAt As Long, _
    ByVal faceRoom As Double, _
    ByVal fontFace As String, _
    ByVal resolvedSize As Double, _
    ByRef windowStart As Long, _
    ByRef windowEnd As Long _
)
    Dim lowMark As Long
    Dim highMark As Long
    Dim midMark As Long

    windowStart = 1
    windowEnd = Len(lineText)
    If windowEnd = 0 Then Exit Sub
    If WordsWidth(lineText, fontFace, resolvedSize, mFontBold) <= faceRoom Then Exit Sub
    windowEnd = 0
    If caretAt > 0 Then
        windowEnd = caretAt + 1
        If windowEnd > Len(lineText) Then windowEnd = Len(lineText)
        ' A start further right leaves a narrower stretch, so the leftmost
        ' start that fits is found by halving.
        lowMark = 1
        highMark = windowEnd
        Do While lowMark < highMark
            midMark = (lowMark + highMark) \ 2
            If FaceWindowFits(lineText, midMark, windowEnd, faceRoom, fontFace, resolvedSize) Then
                highMark = midMark
            Else
                lowMark = midMark + 1
            End If
        Loop
        windowStart = lowMark
        If windowStart > 1 Then Exit Sub
    End If
    ' From the line's start, as far right as fits; the whole line did not.
    lowMark = windowEnd
    highMark = Len(lineText) - 1
    Do While lowMark < highMark
        midMark = (lowMark + highMark + 1) \ 2
        If FaceWindowFits(lineText, 1, midMark, faceRoom, fontFace, resolvedSize) Then
            lowMark = midMark
        Else
            highMark = midMark - 1
        End If
    Loop
    windowEnd = lowMark
End Sub

' Whether a stretch of a face line fits the face with the ellipses that
' mark what it cuts off either side.
Private Function FaceWindowFits( _
    ByVal lineText As String, _
    ByVal windowStart As Long, _
    ByVal windowEnd As Long, _
    ByVal faceRoom As Double, _
    ByVal fontFace As String, _
    ByVal resolvedSize As Double _
) As Boolean
    Dim windowWords As String

    windowWords = Mid$(lineText, windowStart, windowEnd - windowStart + 1)
    If windowStart > 1 Then windowWords = ChrW(8230) & windowWords
    If windowEnd < Len(lineText) Then windowWords = windowWords & ChrW(8230)
    FaceWindowFits = (WordsWidth(windowWords, fontFace, resolvedSize, mFontBold) <= faceRoom)
End Function

' The width words take in a font, measured, or when they cannot be
' measured, an estimate of 0.58 of the font size a character.
Private Function WordsWidth( _
    ByVal someWords As String, _
    ByVal fontFace As String, _
    ByVal textSize As Double, _
    ByVal wordsBold As Boolean _
) As Double
    If LenB(someWords) = 0 Then Exit Function
    WordsWidth = ReDimUI.TextWidthPoints(someWords, fontFace, textSize, wordsBold)
    If WordsWidth = 0 Then WordsWidth = Len(someWords) * textSize * 0.58
End Function

' Words cut to fit a width, measured in a font: whole when they fit,
' otherwise the longest start that fits before an ellipsis, the ellipsis
' alone when no letter does, and nothing when not even it fits.
Private Function FitWordsToWidth( _
    ByVal someWords As String, _
    ByVal roomPoints As Double, _
    ByVal fontFace As String, _
    ByVal textSize As Double, _
    ByVal wordsBold As Boolean _
) As String
    Dim lowMark As Long
    Dim highMark As Long
    Dim midMark As Long

    If WordsWidth(someWords, fontFace, textSize, wordsBold) <= roomPoints Then
        FitWordsToWidth = someWords
        Exit Function
    End If
    highMark = Len(someWords) - 1
    Do While lowMark < highMark
        midMark = (lowMark + highMark + 1) \ 2
        If WordsWidth(RTrim$(Left$(someWords, midMark)) & ChrW(8230), fontFace, textSize, _
            wordsBold) <= roomPoints Then
            lowMark = midMark
        Else
            highMark = midMark - 1
        End If
    Loop
    If lowMark = 0 And WordsWidth(ChrW(8230), fontFace, textSize, wordsBold) > roomPoints Then
        Exit Function
    End If
    FitWordsToWidth = RTrim$(Left$(someWords, lowMark)) & ChrW(8230)
End Function

' A caption part's words cut to the part's width past its left inset, so
' a long item ends in an ellipsis instead of running past its control.
Private Function FittedCaption( _
    ByVal captionText As String, _
    ByVal captionWidth As Double, _
    ByVal themeValue As ReDimUI _
) As String
    Dim resolvedSize As Double

    resolvedSize = mFontSize
    If resolvedSize <= 0 Then resolvedSize = themeValue.BaseFontSize
    FittedCaption = FitWordsToWidth(captionText, captionWidth - 2, themeValue.FontName, _
        resolvedSize, mFontBold)
End Function

' Cuts a one-line face's text to the longest start that fits on one line
' with an ellipsis, measured from the drawn text: a face that holds its
' text costs one read, and one that does not a few writes. More than
' half a line past the first is a second line, whatever the font's
' line height.
Private Sub FitFaceLine(ByVal faceShape As Shape, ByVal fullText As String, ByVal textSize As Double)
    Dim lineTall As Double
    Dim fitLow As Long
    Dim fitHigh As Long
    Dim fitMid As Long

    mFaceTrimmed = False
    If Len(fullText) < 2 Then Exit Sub
    lineTall = FaceLineHeight(faceShape.Parent, textSize) * 1.5
    With faceShape.TextFrame2.TextRange
        If .BoundHeight <= lineTall Then Exit Sub
        fitLow = 0
        fitHigh = Len(fullText) - 1
        Do While fitLow < fitHigh
            fitMid = (fitLow + fitHigh + 1) \ 2
            .Text = Left$(fullText, fitMid) & ChrW(8230)
            If .BoundHeight <= lineTall Then
                fitLow = fitMid
            Else
                fitHigh = fitMid - 1
            End If
        Loop
        .Text = RTrim$(Left$(fullText, fitLow)) & ChrW(8230)
    End With
    mFaceTrimmed = True
End Sub

' The height a face line takes, needed before the text is written: the
' pitch Office gives the theme's font with a sliver over it, so Office
' never finds a line a hair too tall to draw, and never less than 1.35
' of the size, which Western fonts keep. Meiryo and Microsoft YaHei take
' over 1.7 of theirs, where a field sized at 1.35 dropped its last line.
Private Function FaceLineHeight(ByVal hostSheet As Worksheet, ByVal resolvedSize As Double) As Double
    FaceLineHeight = ReDimUI.LinePitchPoints(hostSheet, OwnerApp.Theme.FontName, resolvedSize, _
        mFontBold) * 1.01
    If FaceLineHeight < resolvedSize * 1.35 Then FaceLineHeight = resolvedSize * 1.35
End Function

' The selection shows as a highlight in the accent with accent ink. Excel
' offers no way to take a highlight off, and a text write spreads the
' first character's formatting over the rest, so once a field has shown
' a selection its face is reset (the fill as highlight, the resolved
' ink) whenever marks change or the face is rewritten or restyled.
' Completion letters read in muted ink, painted again after every
' rewrite for the same reason.
Private Sub PaintFieldMarks( _
    ByVal mainShape As Shape, _
    ByVal themeValue As ReDimUI, _
    ByVal inkColor As Long, _
    ByVal focusedField As Boolean, _
    ByVal faceRewritten As Boolean _
)
    Dim marksWanted As Boolean
    Dim resetWanted As Boolean
    Dim ghostKey As String
    Dim selFrom As Long
    Dim selTo As Long
    Dim idx As Long
    Dim runStart As Long
    Dim inRun As Boolean

    If mSelAnchor < 0 Or mSelAnchor > Len(mText) Then mSelAnchor = mCaretPos
    marksWanted = focusedField And HasSelection()
    If focusedField And mGhostFaceLength > 0 Then
        ghostKey = CStr(mGhostFaceStart) & "+" & CStr(mGhostFaceLength)
    End If
    resetWanted = marksWanted Or mMarksPainted _
        Or (mHighlightTouched And faceRewritten)
    If Not resetWanted And ghostKey = mAppliedGhostKey Then
        If Not faceRewritten Or LenB(ghostKey) = 0 Then Exit Sub
    End If
    On Error Resume Next
    With mainShape.TextFrame2.TextRange
        If resetWanted Then
            .Font.Highlight.RGB = ResolveSurfaceFill(themeValue)
            .Font.Fill.ForeColor.RGB = inkColor
            If marksWanted Then
                selFrom = SelStart() + 1
                selTo = SelStart() + SelLength()
                For idx = 1 To mFaceLength + 1
                    inRun = False
                    If idx <= mFaceLength Then
                        inRun = (mFaceMap(idx) >= selFrom And mFaceMap(idx) <= selTo)
                    End If
                    If inRun Then
                        If runStart = 0 Then runStart = idx
                    ElseIf runStart > 0 Then
                        With .Characters(runStart, idx - runStart).Font
                            .Highlight.RGB = themeValue.PrimaryColor
                            .Fill.ForeColor.RGB = themeValue.OnPrimaryColor
                        End With
                        runStart = 0
                    End If
                Next idx
            End If
        ElseIf LenB(mAppliedGhostKey) > 0 And Not faceRewritten Then
            ' Completion letters that went without a rewrite give the
            ' ink back.
            .Font.Fill.ForeColor.RGB = inkColor
        End If
        If LenB(ghostKey) > 0 Then
            .Characters(mGhostFaceStart, mGhostFaceLength).Font.Fill _
                .ForeColor.RGB = themeValue.OnMutedColor
        End If
    End With
    On Error GoTo 0
    If resetWanted Then
        mHighlightTouched = True
        mMarksPainted = marksWanted
    End If
    mAppliedGhostKey = ghostKey
End Sub

Private Function ResolveSpinnerColor(ByVal themeValue As ReDimUI) As Long
    If mFillColor >= 0 Then
        ResolveSpinnerColor = mFillColor
    Else
        ResolveSpinnerColor = themeValue.PrimaryColor
    End If
End Function

Private Sub ApplyText(ByVal mainShape As Shape, ByVal themeValue As ReDimUI)
    Dim shownText As String
    Dim resolvedColor As Long
    Dim resolvedSize As Double
    Dim textChanged As Boolean

    If mKind = KIND_SPINNER Or mKind = KIND_TOGGLE Or mKind = KIND_OVERLAY _
        Or mKind = KIND_IMAGE Or mKind = KIND_SKELETON Or mKind = KIND_TABLE _
        Or mKind = KIND_STACK Or mKind = KIND_SPARKLINE _
        Or IsCompositeDrawnKind() Then Exit Sub
    If (mKind = KIND_INPUT Or mKind = KIND_COMBO) And Not IsFloatField() Then
        Exit Sub
    End If
    shownText = ResolveText()
    ' An icon leads the text, or stands alone.
    If LenB(mIconGlyph) > 0 Then
        If LenB(shownText) > 0 Then
            shownText = mIconGlyph & "  " & shownText
        Else
            shownText = mIconGlyph
        End If
    End If
    resolvedColor = ResolveTextColor(themeValue)
    resolvedSize = mFontSize
    If resolvedSize <= 0 Then
        resolvedSize = themeValue.BaseFontSize
        If mKind = KIND_BADGE Then resolvedSize = resolvedSize - 2
    End If
    ' Shape text cannot scroll, so a focused field renders a window of
    ' its buffer that follows the caret. The full text stays in the
    ' buffer and commits intact.
    Dim focusedField As Boolean
    If IsFloatField() Then
        focusedField = ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId)
        If focusedField Then
            If mKind = KIND_COMBO Then
                shownText = BuildFace(mainShape.Parent, resolvedSize, GhostRest(mainShape.Parent))
            Else
                shownText = BuildFace(mainShape.Parent, resolvedSize)
            End If
        ElseIf LenB(mText) = 0 And LenB(mPlaceholder) > 0 Then
            shownText = mPlaceholder
        ElseIf mMasked Then
            shownText = String$(Len(mText), ChrW(8226))
        End If
        ' A placeholder reads in muted ink.
        If LenB(mText) = 0 And LenB(mPlaceholder) > 0 Then
            resolvedColor = themeValue.OnMutedColor
        End If
    End If
    ' A new theme restyles the font below; the words, margins, and
    ' alignment it cannot change stand.
    Dim styledFull As Boolean
    styledFull = Not mAppliedValid And Not mThemeOnly
    If styledFull Then
        mainShape.TextFrame2.MarginLeft = 6
        mainShape.TextFrame2.MarginRight = FaceMarginRight()
        mainShape.TextFrame2.MarginTop = 3
        mainShape.TextFrame2.MarginBottom = 3
        mainShape.TextFrame2.VerticalAnchor = msoAnchorMiddle
        mainShape.TextFrame2.WordWrap = msoTrue
        If mKind = KIND_BADGE Then
            mainShape.TextFrame2.MarginLeft = 4
            mainShape.TextFrame2.MarginRight = 4
            mainShape.TextFrame2.MarginTop = 0
            mainShape.TextFrame2.MarginBottom = 0
            mainShape.TextFrame2.WordWrap = msoFalse
        End If
        If mKind = KIND_BUTTON Or mKind = KIND_BADGE Then
            mainShape.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        Else
            mainShape.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
        End If
        If mKind = KIND_CARD Or mMultiLine Then
            mainShape.TextFrame2.VerticalAnchor = msoAnchorTop
        End If
        ' A multi-line field's margins give back the inset its corner
        ' takes, so its lines start and end where FaceLineHeight counts.
        If IsFloatField() Then
            HoldFieldCorner mainShape
            If mMultiLine Then
                mainShape.TextFrame2.MarginTop = 3 - MULTILINE_TEXT_INSET
                mainShape.TextFrame2.MarginBottom = 3 - MULTILINE_TEXT_INSET
            End If
        End If
    End If
    ' Measured, not assumed: replacing shape text preserves uniform
    ' character formatting, so the font block runs only when the style
    ' itself changed or the text crossed an empty transition (the one
    ' case the measurement did not cover). Steady-state typing is a
    ' single text write per keystroke.
    Dim mustRestyle As Boolean
    mustRestyle = (Not mAppliedValid) _
        Or mAppliedTextColor <> resolvedColor _
        Or mAppliedFontSize <> resolvedSize _
        Or mAppliedFontBold <> mFontBold _
        Or mAppliedIconGlyph <> mIconGlyph
    textChanged = styledFull Or (mAppliedText <> shownText)
    If textChanged Then
        ' Replaced text takes its first character's font, which an icon
        ' holds in the icon font, and a toned toast's icon in the tone's
        ' color, which the toast's words then took.
        If LenB(mAppliedText) = 0 Or LenB(shownText) = 0 _
            Or LenB(mIconGlyph) > 0 Or mKind = KIND_TOAST Then
            mustRestyle = True
        End If
        mainShape.TextFrame2.TextRange.Text = shownText
        mAppliedText = shownText
    End If
    If mustRestyle Then
        With mainShape.TextFrame2.TextRange.Font
            .Name = themeValue.FontName
            .Size = resolvedSize
            .Bold = BoolToMso(mFontBold Or mKind = KIND_BUTTON Or mKind = KIND_BADGE _
                Or mIsMenu)
            .Fill.ForeColor.RGB = resolvedColor
        End With
        If LenB(mIconGlyph) > 0 Then
            With mainShape.TextFrame2.TextRange.Characters(1, 1).Font
                .Name = ReDimUI.IconFont
                .Bold = msoFalse
            End With
        End If
        mAppliedTextColor = resolvedColor
        mAppliedFontSize = resolvedSize
        mAppliedFontBold = mFontBold
        mAppliedIconGlyph = mIconGlyph
    End If
    ' A one-line face at rest ends in an ellipsis where its text is cut,
    ' instead of stopping mid-word as if that were all of it.
    If (mKind = KIND_SELECT Or mKind = KIND_DATE _
        Or (IsFloatField() And Not mMultiLine)) And Not focusedField Then
        If textChanged Or mustRestyle Or mAppliedFitWidth <> mWidth Then
            mAppliedFitWidth = mWidth
            If mFaceTrimmed And Not textChanged Then
                mainShape.TextFrame2.TextRange.Text = shownText
            End If
            FitFaceLine mainShape, shownText, resolvedSize
        End If
    ElseIf mFaceTrimmed Then
        mainShape.TextFrame2.TextRange.Text = shownText
        mFaceTrimmed = False
        mAppliedFitWidth = 0
    End If
    If IsFloatField() Then
        PaintFieldMarks mainShape, themeValue, resolvedColor, focusedField, _
            textChanged Or mustRestyle
    End If
    If mKind = KIND_BUTTON Then
        If LenB(mAccessKey) > 0 Or LenB(mAppliedAccessKey) > 0 Then
            If textChanged Or mustRestyle Or mAppliedAccessKey <> mAccessKey Then
                MarkAccessKey mainShape, shownText
            End If
        End If
    End If
End Sub

' Underlines the access key's first appearance in the shown text.
Private Sub MarkAccessKey(ByVal keyedShape As Shape, ByVal shownText As String)
    Dim keyAt As Long

    mAppliedAccessKey = mAccessKey
    On Error Resume Next
    With keyedShape.TextFrame2.TextRange
        .Font.UnderlineStyle = msoNoUnderline
        If LenB(mAccessKey) > 0 Then
            keyAt = InStr(1, shownText, mAccessKey, vbTextCompare)
            If keyAt > 0 Then
                .Characters(keyAt, 1).Font.UnderlineStyle = msoUnderlineSingleLine
            End If
        End If
    End With
    On Error GoTo 0
End Sub

' Keys for a focused control that is not a text field. Tab and Shift+Tab
' move focus; Esc closes an open list, cancels a modal, or leaves; the
' rest is per kind, with Enter clicking a button or the app's default
' button.
Private Sub HandleControlKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Select Case keyText
        Case "{TAB}", "{BACKTAB}"
            If mSelectOpen And (mKind = KIND_DATE Or mIsMenu) Then CloseDropList
            If mKind = KIND_SELECT And mSelectOpen Then
                ' Tab takes the highlighted item, as a native list does.
                If HighlightedItem() >= 1 Then
                    If PickSelectItem(hostApp, HighlightedItem()) Then
                        RunClickHandlers hostApp
                    End If
                Else
                    CloseDropList
                End If
            End If
            ' With no other stop focus leaves, except from a dialog's one
            ' button, which keeps it until the dialog closes.
            If Not hostApp.MoveFocusFrom(mComponentId, keyText = "{TAB}") Then
                If Not hostApp.ModalUp Then LeaveFocus hostApp, True
            End If
            Exit Sub
        Case "{ESC}"
            If ClearListFilter() Then
                Exit Sub
            ElseIf mSelectOpen Then
                CloseDropList
            ElseIf hostApp.ModalUp Then
                hostApp.CancelModal
            Else
                LeaveFocus hostApp, True
            End If
            Exit Sub
    End Select
    Select Case mKind
        Case KIND_BUTTON, KIND_IMAGE
            If keyText = " " Or keyText = "{ENTER}" Then ActivateByKey
        Case KIND_TOGGLE, KIND_TICKBOX
            If keyText = " " Then
                ActivateByKey
            ElseIf keyText = "{ENTER}" Then
                hostApp.ClickDefaultButton
            End If
        Case KIND_RADIO
            HandleRadioKey hostApp, keyText
        Case KIND_TABS
            HandleTabsKey hostApp, keyText
        Case KIND_DATE
            HandleDateKey hostApp, keyText
        Case KIND_TABLE
            HandleTableKey hostApp, keyText
        Case KIND_EXPANDER
            If keyText = " " Or keyText = "{ENTER}" Then
                ActivateByKey
            ElseIf (keyText = "{RIGHT}" And Not mChecked) _
                Or (keyText = "{LEFT}" And mChecked) Then
                ToggleExpander hostApp
                RunClickHandlers hostApp
            End If
        Case KIND_STEPPER
            HandleStepperKey hostApp, keyText
        Case KIND_SLIDEBAR
            HandleSliderKey hostApp, keyText
        Case KIND_SELECT
            HandleSelectKey hostApp, keyText
        Case KIND_CHECKLIST
            HandleCheckListKey hostApp, keyText
        Case KIND_TRANSFER
            HandleTransferKey hostApp, keyText
    End Select
End Sub

' A key standing in for a click takes the mouse's own path: debounce,
' handlers, and the sender context included.
Private Sub ActivateByKey()
    ReDimUI.DispatchShape ShapeName
End Sub

' Left and Right move to the tab beside, wrapping at the ends; Home and
' End go to the first and last. The tab shown follows the keys.
Private Sub HandleTabsKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim tabTotal As Long
    Dim aimTab As Long

    tabTotal = ItemCount
    If tabTotal = 0 Then Exit Sub
    Select Case keyText
        Case "{LEFT}", "{CTRLPGUP}"
            aimTab = ShownTab() - 1
            If aimTab < 1 Then aimTab = tabTotal
        Case "{RIGHT}", "{CTRLPGDN}"
            aimTab = ShownTab() + 1
            If aimTab > tabTotal Then aimTab = 1
        Case "{HOME}"
            aimTab = 1
        Case "{END}"
            aimTab = tabTotal
        Case "{ENTER}"
            hostApp.ClickDefaultButton
    End Select
    If aimTab = 0 Then Exit Sub
    If SelectTab(hostApp, aimTab) Then RunClickHandlers hostApp
End Sub

' The keys move the selection itself, and each move writes the state and
' fires OnChange as a click would. Every move passes over disabled
' items. The arrows wrap; Page Up and Page Down move a window's worth of
' rows in a long group, or to the ends in a short one; letters jump by
' name, as in a SelectBox.
Private Sub HandleRadioKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim itemTotal As Long
    Dim aimRow As Long
    Dim shownTotal As Long
    Dim windowRows As Long
    Dim pageRows As Long

    itemTotal = ItemCount
    If itemTotal = 0 Then Exit Sub
    Select Case keyText
        Case "{UP}", "{LEFT}"
            aimRow = RadioStep(-1)
        Case "{DOWN}", "{RIGHT}"
            aimRow = RadioStep(1)
        Case "{HOME}"
            aimRow = PickableNear(1, 1)
        Case "{END}"
            aimRow = PickableNear(itemTotal, -1)
        Case "{PGUP}", "{PGDN}"
            RowListWindow shownTotal, windowRows
            pageRows = itemTotal
            If windowRows < itemTotal Then pageRows = windowRows - 1
            If pageRows < 1 Then pageRows = 1
            If keyText = "{PGUP}" Then
                aimRow = CLng(mValue) - pageRows
                If aimRow < 1 Then aimRow = 1
                aimRow = PickableNear(aimRow, -1)
                If aimRow = 0 Then aimRow = PickableNear(1, 1)
            Else
                aimRow = CLng(mValue) + pageRows
                If aimRow > itemTotal Then aimRow = itemTotal
                aimRow = PickableNear(aimRow, 1)
                If aimRow = 0 Then aimRow = PickableNear(itemTotal, -1)
            End If
        Case " "
            If CLng(mValue) = 0 Then aimRow = PickableNear(1, 1)
        Case "{ENTER}"
            hostApp.ClickDefaultButton
        Case Else
            aimRow = TypeAheadItem(keyText, CLng(mValue))
    End Select
    If aimRow = 0 Then Exit Sub
    RevealListRow aimRow
    If SelectRadioRow(hostApp, aimRow) Then RunClickHandlers hostApp
End Sub

' The next enabled row from the selection in one direction, wrapping at
' the ends; 0 when no other row can be picked.
Private Function RadioStep(ByVal stepDirection As Long) As Long
    Dim itemTotal As Long
    Dim probe As Long
    Dim stepNo As Long

    itemTotal = ItemCount
    probe = CLng(mValue)
    For stepNo = 1 To itemTotal
        probe = probe + stepDirection
        If probe < 1 Then probe = itemTotal
        If probe > itemTotal Then probe = 1
        If ItemPickable(probe) Then
            RadioStep = probe
            Exit Function
        End If
    Next stepNo
End Function

' A click or key on a row: a disabled row takes nothing.
Private Function SelectRadioRow(ByVal hostApp As ReDimUI, ByVal rowNumber As Long) As Boolean
    If Not ItemPickable(rowNumber) Then Exit Function
    If rowNumber = CLng(mValue) Then Exit Function
    TakeItem hostApp, rowNumber
    SelectRadioRow = True
End Function

' An item becomes the selection of a select, radio group, or tab strip:
' its value, or its text, goes to WritesTo, a Required pick is checked
' again, and the control redraws.
Private Sub TakeItem(ByVal hostApp As ReDimUI, ByVal itemNumber As Long)
    mValue = itemNumber
    If LenB(mWritesToKey) > 0 Then
        WriteOwnKey hostApp, ItemStateValue(ItemAt(itemNumber))
    End If
    RecheckPick hostApp
    Touch
End Sub

' Arrows step, Page Up and Page Down step ten times, Home and End jump
' to the range ends; each change fires OnChange.
Private Sub HandleStepperKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim aimValue As Double

    If keyText = "{ENTER}" Then
        hostApp.ClickDefaultButton
        Exit Sub
    End If
    If Not ValueKeyAim(keyText, mSliderStep, 10# * mSliderStep, aimValue) Then Exit Sub
    If SetStepperValue(hostApp, aimValue) Then RunClickHandlers hostApp
End Sub

' The value a Stepper's or SlideBar's key aims at: the arrows move a
' step, Page Up and Page Down a page, Home and End go to the range's
' ends, and digits set the number typed. False for any other key.
Private Function ValueKeyAim( _
    ByVal keyText As String, _
    ByVal smallStep As Double, _
    ByVal pageStep As Double, _
    ByRef aimValue As Double _
) As Boolean
    ValueKeyAim = True
    Select Case keyText
        Case "{UP}", "{RIGHT}"
            aimValue = mValue + smallStep
        Case "{DOWN}", "{LEFT}"
            aimValue = mValue - smallStep
        Case "{PGUP}"
            aimValue = mValue + pageStep
        Case "{PGDN}"
            aimValue = mValue - pageStep
        Case "{HOME}"
            aimValue = mSliderMin
        Case "{END}"
            aimValue = mSliderMax
        Case Else
            ValueKeyAim = TypedNumber(keyText, aimValue)
    End Select
End Function

' Digits typed within a second of each other build a number, as in an
' up-down control's edit box; a minus leads it when the range goes below
' zero. True with the number typed so far, for a Stepper or SlideBar.
Private Function TypedNumber(ByVal keyText As String, ByRef typedValue As Double) As Boolean
    If Not (keyText Like "[0-9]" Or (keyText = "-" And mSliderMin < 0)) Then Exit Function
    If GetTickCount64() - mTypeAheadMs > 1000 Then mTypeAhead = vbNullString
    mTypeAheadMs = GetTickCount64()
    If keyText = "-" Then
        mTypeAhead = "-"
        Exit Function
    End If
    mTypeAhead = mTypeAhead & keyText
    typedValue = CDbl(mTypeAhead)
    TypedNumber = True
End Function

' Clamps to the range and, when the value moves, writes it and its
' state. True when it moved; the caller runs the handlers.
Private Function SetStepperValue(ByVal hostApp As ReDimUI, ByVal aimValue As Double) As Boolean
    If aimValue < mSliderMin Then aimValue = mSliderMin
    If aimValue > mSliderMax Then aimValue = mSliderMax
    If aimValue = mValue Then Exit Function
    mValue = aimValue
    If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, mValue
    Touch
    SetStepperValue = True
End Function

' Arrows move a step, Page Up and Page Down a tenth of the range (in
' whole steps), Home and End the ends, and typed digits set the value,
' as a Stepper's do; each change fires OnChange.
Private Sub HandleSliderKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim aimValue As Double
    Dim smallStep As Double
    Dim pageStep As Double

    smallStep = mSliderStep
    pageStep = CLng((mSliderMax - mSliderMin) / 10 / smallStep) * smallStep
    If pageStep < smallStep Then pageStep = smallStep
    If keyText = "{ENTER}" Then
        hostApp.ClickDefaultButton
        Exit Sub
    End If
    If Not ValueKeyAim(keyText, smallStep, pageStep, aimValue) Then Exit Sub
    If aimValue < mSliderMin Then aimValue = mSliderMin
    If aimValue > mSliderMax Then aimValue = mSliderMax
    If aimValue = mValue Then Exit Sub
    SlideToFraction hostApp, (aimValue - mSliderMin) / (mSliderMax - mSliderMin), True
End Sub

' A focused select. Closed, arrows and Home, End, Page Up, and Page
' Down change the selection directly, as a native drop-down does, and
' Space, Alt+Down, and F4 open the list. Open, they move the highlight,
' Enter, Space, or Alt+Up take it, and F4 closes. Typed letters jump to
' the next item starting with them, open or closed.
Private Sub HandleSelectKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim itemTotal As Long
    Dim aimRow As Long
    Dim anchorItem As Long
    Dim stepDirection As Long

    itemTotal = ItemCount
    If itemTotal = 0 Then
        ' An open empty list closes on the keys that take a pick. A
        ' closed empty menu opens on its keys and shows it has no items,
        ' as a click does, where Enter clicked the app's default button;
        ' Enter on a closed empty select is still the form's.
        If mSelectOpen Then
            Select Case keyText
                Case "{ENTER}", " ", "{ALTUP}", "{ALTDOWN}", "{F4}"
                    CloseDropList
            End Select
        ElseIf mIsMenu Then
            Select Case keyText
                Case " ", "{ENTER}", "{DOWN}", "{UP}", "{ALTDOWN}", "{F4}"
                    OpenListByKey hostApp.Sheet, 1
            End Select
        ElseIf keyText = "{ENTER}" Then
            hostApp.ClickDefaultButton
        End If
        Exit Sub
    End If
    If mFilterable Then
        If SelectFilterKey(hostApp, keyText) Then Exit Sub
    End If
    ' Moves land on items that can be picked, passing over disabled
    ' items and group headers in the direction of travel.
    If mSelectOpen Then
        anchorItem = mListHighlight
        If anchorItem < 1 Then anchorItem = CLng(mValue)
        If Not MoveKeyAim(keyText, anchorItem, 1, itemTotal, mListRows, aimRow, stepDirection) Then
            Select Case keyText
                Case "{ENTER}", " ", "{ALTUP}"
                    ' Alt+Up takes a select's highlight but only closes a
                    ' menu, whose highlight is a command to run.
                    If mListHighlight < 1 Or (mIsMenu And keyText = "{ALTUP}") Then
                        CloseDropList
                    ElseIf PickSelectItem(hostApp, mListHighlight) Then
                        RunClickHandlers hostApp
                    End If
                    Exit Sub
                Case "{F4}", "{ALTDOWN}"
                    CloseDropList
                    Exit Sub
            End Select
            aimRow = TypeAheadItem(keyText, anchorItem)
            If aimRow = 0 Then Exit Sub
        End If
        aimRow = PickableNear(aimRow, stepDirection)
        If aimRow = 0 Then Exit Sub
        HighlightListItem aimRow
        Exit Sub
    End If
    ' A closed menu opens on the keys that open a list; it has no
    ' selection for the arrows to move.
    If mIsMenu Then
        Select Case keyText
            Case " ", "{ENTER}", "{DOWN}", "{UP}", "{ALTDOWN}", "{F4}"
                OpenListByKey hostApp.Sheet, 1
        End Select
        Exit Sub
    End If
    ' Left and Right step a closed list as Up and Down do.
    anchorItem = CLng(mValue)
    If Not MoveKeyAim(keyText, anchorItem, 1, itemTotal, mListRows, aimRow, stepDirection, True) Then
        Select Case keyText
            Case " ", "{ALTDOWN}", "{F4}"
                OpenListByKey hostApp.Sheet, IIf(anchorItem >= 1, anchorItem, 1)
                Exit Sub
            Case "{ENTER}"
                hostApp.ClickDefaultButton
                Exit Sub
        End Select
        aimRow = TypeAheadItem(keyText, anchorItem)
        If aimRow = 0 Then Exit Sub
    End If
    aimRow = PickableNear(aimRow, stepDirection)
    If aimRow = 0 Then Exit Sub
    If PickSelectItem(hostApp, aimRow) Then RunClickHandlers hostApp
End Sub

' Opens the list from a key, the highlight on the first row from fromRow
' down that can be picked, and draws it even when no row can be.
Private Sub OpenListByKey(ByVal hostSheet As Worksheet, ByVal fromRow As Long)
    Dim aimRow As Long

    OpenDropList hostSheet
    aimRow = PickableNear(fromRow, 1)
    If aimRow > 0 Then
        HighlightListItem aimRow
    Else
        Touch
    End If
End Sub

' Where an arrow, Page Up, Page Down, Home, or End aims from anchorRow
' among rows firstRow to lastRow, a page being pageRows, and which way to
' look from there for a row that can take the aim. sideArrows lets Left
' and Right step as Up and Down do. False for any other key.
Private Function MoveKeyAim( _
    ByVal keyText As String, _
    ByVal anchorRow As Long, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal pageRows As Long, _
    ByRef aimRow As Long, _
    ByRef stepDirection As Long, _
    Optional ByVal sideArrows As Boolean _
) As Boolean
    stepDirection = 1
    If Not sideArrows Then
        If keyText = "{LEFT}" Or keyText = "{RIGHT}" Then Exit Function
    End If
    MoveKeyAim = True
    Select Case keyText
        Case "{UP}", "{LEFT}"
            aimRow = anchorRow - 1
            stepDirection = -1
        Case "{DOWN}", "{RIGHT}"
            aimRow = anchorRow + 1
        Case "{PGUP}"
            aimRow = anchorRow - pageRows
            stepDirection = -1
        Case "{PGDN}"
            aimRow = anchorRow + pageRows
        Case "{HOME}"
            aimRow = firstRow
        Case "{END}"
            aimRow = lastRow
            stepDirection = -1
        Case Else
            MoveKeyAim = False
    End Select
End Function

' A Filterable list's keys. Letters and Backspace edit the filter, and a
' letter on a closed list opens it; while the filter holds letters the
' arrows, Page Up and Page Down, Home, and End move among the matches,
' Space types a space, and Enter or Alt+Up takes the match highlighted.
' True when the key was handled here.
Private Function SelectFilterKey(ByVal hostApp As ReDimUI, ByVal keyText As String) As Boolean
    Dim typedChar As String
    Dim aimMatch As Long
    Dim stepDirection As Long
    Dim pickedItem As Long

    typedChar = TypedKeyChar(keyText)
    If typedChar = "{BS}" Then
        If Not mSelectOpen Or LenB(mSelectFilter) = 0 Then Exit Function
        SetSelectFilter Left$(mSelectFilter, Len(mSelectFilter) - 1)
        SelectFilterKey = True
        Exit Function
    End If
    If Len(typedChar) = 1 And (typedChar <> " " Or LenB(mSelectFilter) > 0) Then
        If Not mSelectOpen Then OpenDropList hostApp.Sheet
        SetSelectFilter mSelectFilter & typedChar
        SelectFilterKey = True
        Exit Function
    End If
    If Not mSelectOpen Or LenB(mSelectFilter) = 0 Or mListMatches Is Nothing Then Exit Function
    If Not MoveKeyAim(keyText, mListHighlight, 1, mListMatches.Count, mListRows, aimMatch, stepDirection) Then
        If keyText = "{ALTUP}" And mIsMenu Then
            ' Alt+Up only closes a menu, filtered or not: its highlight is
            ' a command to run.
            CloseDropList
            SelectFilterKey = True
        ElseIf keyText = "{ENTER}" Or keyText = "{ALTUP}" Then
            pickedItem = HighlightedItem()
            If pickedItem >= 1 Then
                If PickSelectItem(hostApp, pickedItem) Then RunClickHandlers hostApp
            Else
                CloseDropList
            End If
            SelectFilterKey = True
        End If
        Exit Function
    End If
    aimMatch = PickableMatchNear(aimMatch, stepDirection)
    If aimMatch > 0 Then HighlightListItem aimMatch
    SelectFilterKey = True
End Function

' Filters an open Filterable list and highlights its first match that
' can be picked, from the top of the window.
Private Sub SetSelectFilter(ByVal filterText As String)
    mSelectFilter = filterText
    mListOffset = 0
    Set mListMatches = BuildListMatches(OwnerApp.Sheet)
    mListHighlight = PickableMatchNear(1, 1)
    Touch
End Sub

' The match nearest a target whose item can be picked; 0 when none can,
' or no filter has built the matches.
Private Function PickableMatchNear(ByVal aimMatch As Long, ByVal stepDirection As Long) As Long
    If mListMatches Is Nothing Then Exit Function
    PickableMatchNear = PickableNear(aimMatch, stepDirection, mListMatches)
End Function

' The item an open select's highlight stands on: its match's item while
' a filter narrows the list, where rows and items part; 0 for none.
Private Function HighlightedItem() As Long
    If mListHighlight < 1 Then Exit Function
    If LenB(mSelectFilter) = 0 Or mListMatches Is Nothing Then
        HighlightedItem = mListHighlight
    ElseIf mListHighlight <= mListMatches.Count Then
        HighlightedItem = CLng(mListMatches.Item(mListHighlight))
    End If
End Function

' Moves an open select's highlight, scrolling the window to keep it in
' view.
Private Sub HighlightListItem(ByVal itemIndex As Long)
    mListHighlight = itemIndex
    If mListHighlight > mListOffset + mListRows Then
        mListOffset = mListHighlight - mListRows
    ElseIf mListHighlight <= mListOffset Then
        mListOffset = mListHighlight - 1
    End If
    Touch
End Sub

' Takes an item into the select and closes its list. True when the
' value changed, which is when the caller runs the handlers; taking the
' current item again only closes the list.
Private Function PickSelectItem(ByVal hostApp As ReDimUI, ByVal itemIndex As Long) As Boolean
    ' A highlight left on a row that can no longer be picked, its item
    ' disabled or the list changed under it, takes nothing.
    If Not ItemPickable(itemIndex) Then Exit Function
    ' A menu keeps no selection: its pick runs the command.
    If mIsMenu Then
        RunMenuCommand hostApp, ItemAt(itemIndex)
        Exit Function
    End If
    mSelectOpen = False
    mListHighlight = 0
    If itemIndex = CLng(mValue) Then
        Touch
        Exit Function
    End If
    TakeItem hostApp, itemIndex
    PickSelectItem = True
End Function

' Type-ahead: letters typed within a second of each other build a
' prefix, and the answer is the next item that starts with it, counted
' from the current one; one letter typed again steps through the items
' that start with it. 0 when nothing matches.
Private Function TypeAheadItem(ByVal keyText As String, ByVal fromItem As Long) As Long
    Dim nowMs As LongLong
    Dim typedPrefix As String
    Dim itemTotal As Long
    Dim startAt As Long
    Dim stepCount As Long
    Dim candidate As Long

    If Len(keyText) <> 1 Then Exit Function
    nowMs = GetTickCount64()
    If nowMs - mTypeAheadMs > 1000 Then mTypeAhead = vbNullString
    mTypeAheadMs = nowMs
    mTypeAhead = mTypeAhead & LCase$(keyText)
    typedPrefix = mTypeAhead
    If Len(typedPrefix) > 1 And typedPrefix = String$(Len(typedPrefix), Left$(typedPrefix, 1)) Then
        typedPrefix = Left$(typedPrefix, 1)
    End If
    itemTotal = ItemCount
    ' One letter looks past the current item; a longer prefix refines
    ' from it, so typing on narrows instead of skipping ahead.
    If Len(typedPrefix) = 1 Then
        startAt = fromItem + 1
    Else
        startAt = fromItem
    End If
    If startAt < 1 Then startAt = 1
    For stepCount = 0 To itemTotal - 1
        candidate = (startAt - 1 + stepCount) Mod itemTotal + 1
        If ItemPickable(candidate) _
            And LCase$(Left$(ItemAt(candidate), Len(typedPrefix))) = typedPrefix Then
            TypeAheadItem = candidate
            Exit Function
        End If
    Next stepCount
End Function

' Up and Down move a cursor through the rows, the select-all header
' included; Space toggles the cursor's row as a click would.
Private Sub HandleCheckListKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim firstRow As Long
    Dim aimRow As Long
    Dim shownTotal As Long
    Dim windowRows As Long
    Dim stepDirection As Long

    If ItemCount = 0 Then Exit Sub
    If TypeListFilter(keyText) Then Exit Sub
    firstRow = IIf(mSelectAllRow, 0, 1)
    RowListWindow shownTotal, windowRows
    ' The cursor walks shown rows (0 is select-all); aimRow is a shown
    ' position until the end, where it turns back into an item. A page
    ' is the window, and a list that shows every row pages to its ends.
    aimRow = PanelShownPosition(0, mKeyRow)
    If Not MoveKeyAim(keyText, aimRow, firstRow, shownTotal, windowRows, aimRow, stepDirection) Then
        Select Case keyText
            Case " "
                ' Space toggles the cursor's row only while it shows: a
                ' filter matching nothing left the cursor on a hidden row,
                ' which Space checked unseen.
                If (mKeyRow = 0 And mSelectAllRow) Or PanelShownPosition(0, mKeyRow) >= 1 Then
                    If ToggleCheckRow(hostApp, mKeyRow) Then RunClickHandlers hostApp
                End If
            Case "{SELECTALL}"
                If CheckAllShown(hostApp) Then RunClickHandlers hostApp
            Case "{ENTER}"
                hostApp.ClickDefaultButton
        End Select
        Exit Sub
    End If
    If aimRow < firstRow Then aimRow = firstRow
    If aimRow > shownTotal Then aimRow = shownTotal
    PlaceKeyCursor 0, IIf(aimRow = 0, 0, PanelShownItem(0, aimRow))
    RevealListRow aimRow
    Touch
End Sub

' Select-all under a filter: unchecks the rows that show when all of
' them are checked, else checks them; hidden rows keep their checks.
' False when no row shows, so nothing changed.
Private Function ToggleShownChecks() As Boolean
    Dim shownPos As Long
    Dim allChecked As Boolean

    If PanelShownCount(0) = 0 Then Exit Function
    allChecked = True
    For shownPos = 1 To PanelShownCount(0)
        If Not IndexSetHas(mCheckedSet, PanelShownItem(0, shownPos)) Then
            allChecked = False
        End If
    Next shownPos
    For shownPos = 1 To PanelShownCount(0)
        SetInSet mCheckedSet, PanelShownItem(0, shownPos), Not allChecked
    Next shownPos
    ToggleShownChecks = True
End Function

' Ctrl+A: checks every row that shows, with or without a select-all
' header, and never clears, as Ctrl+A selects all in a native list. True
' when a row changed; the caller runs the handlers.
Private Function CheckAllShown(ByVal hostApp As ReDimUI) As Boolean
    Dim shownPos As Long

    EnsureCheckedSet
    For shownPos = 1 To PanelShownCount(0)
        If Not IndexSetHas(mCheckedSet, PanelShownItem(0, shownPos)) Then
            IndexSetToggle mCheckedSet, PanelShownItem(0, shownPos)
            CheckAllShown = True
        End If
    Next shownPos
    If Not CheckAllShown Then Exit Function
    If LenB(mWritesToKey) > 0 Then
        WriteOwnKey hostApp, CheckedJoined()
    End If
    Touch
End Function

' Toggles one row, or with row 0 the select-all header: from mixed or
' none it checks everything, from all it clears. Writes the state and
' moves the keyboard cursor there. True when anything toggled; the
' caller runs the handlers.
Private Function ToggleCheckRow(ByVal hostApp As ReDimUI, ByVal checkRow As Long) As Boolean
    Dim rowNumber As Long

    EnsureCheckedSet
    If ItemCount = 0 Then Exit Function
    If checkRow = 0 Then
        If Not mSelectAllRow Then Exit Function
        If LenB(mPanelFilter(0)) > 0 Then
            If Not ToggleShownChecks() Then Exit Function
        ElseIf mCheckedSet.Count = ItemCount Then
            Set mCheckedSet = New Collection
        Else
            Set mCheckedSet = New Collection
            For rowNumber = 1 To ItemCount
                mCheckedSet.Add rowNumber
            Next rowNumber
        End If
    Else
        If checkRow < 1 Or checkRow > ItemCount Then Exit Function
        IndexSetToggle mCheckedSet, checkRow
    End If
    PlaceKeyCursor 0, checkRow
    If LenB(mWritesToKey) > 0 Then
        WriteOwnKey hostApp, CheckedJoined()
    End If
    Touch
    ToggleCheckRow = True
End Function

Private Sub PlaceKeyCursor(ByVal panelIndex As Long, ByVal rowNumber As Long)
    mKeyPanel = panelIndex
    mKeyRow = rowNumber
    mKeyCursorSet = True
End Sub

' Up and Down move a cursor through the focused panel's rows, Left and
' Right switch panels, Space toggles the cursor's row in the selection,
' and Enter moves the panel's selection across, or the cursor's row
' when nothing is selected.
Private Sub HandleTransferKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim rowTotal As Long
    Dim aimRow As Long
    Dim rowsShown As Long
    Dim shownPos As Long
    Dim itemNo As Long
    Dim stepDirection As Long

    EnsureTransferCollections
    If TypeListFilter(keyText) Then Exit Sub
    rowsShown = TransferRowCapacity()
    ' The cursor walks the rows the panel shows; aimRow is a shown
    ' position until the end, where it turns back into an item.
    aimRow = PanelShownPosition(mKeyPanel, mKeyRow)
    If Not MoveKeyAim(keyText, aimRow, 1, PanelShownCount(mKeyPanel), rowsShown, aimRow, stepDirection) Then
        Select Case keyText
            Case "{ALTUP}", "{ALTDOWN}"
                ' Alt+Up and Alt+Down reorder the chosen side from its rows,
                ' and the window follows the cursor's row.
                If Not mReorderable Or mKeyPanel <> 1 Then Exit Sub
                ReorderChosen hostApp, (keyText = "{ALTUP}"), True
                aimRow = PanelShownPosition(mKeyPanel, mKeyRow)
            Case "{LEFT}"
                mKeyPanel = 0
            Case "{RIGHT}"
                mKeyPanel = 1
            Case " "
                ' A cursor row the filter hides, as after a mouse move
                ' across, takes nothing.
                If aimRow >= 1 Then
                    IndexSetToggle mPanelSel(mKeyPanel), mKeyRow
                    Touch
                End If
                Exit Sub
            Case "{SELECTALL}"
                ' Ctrl+A selects every row the cursor's panel shows.
                For shownPos = 1 To PanelShownCount(mKeyPanel)
                    itemNo = PanelShownItem(mKeyPanel, shownPos)
                    SetInSet mPanelSel(mKeyPanel), itemNo, True
                Next shownPos
                Touch
                Exit Sub
            Case "{ENTER}"
                ' The cursor's row moves when no selected row shows: a
                ' selection the filter hides moves nothing, and kept the
                ' cursor's row from moving too.
                If Not ShowsSelection(mKeyPanel) And aimRow >= 1 Then
                    mPanelSel(mKeyPanel).Add mKeyRow
                End If
                TransferSelected hostApp, (mKeyPanel = 0)
            Case Else
                Exit Sub
        End Select
    End If
    rowTotal = PanelShownCount(mKeyPanel)
    If aimRow > rowTotal Then aimRow = rowTotal
    If aimRow < 1 Then aimRow = IIf(rowTotal > 0, 1, 0)
    PlaceKeyCursor mKeyPanel, PanelShownItem(mKeyPanel, aimRow)
    ' The panel window follows the cursor.
    If aimRow > mPanelOffset(mKeyPanel) + rowsShown Then
        mPanelOffset(mKeyPanel) = aimRow - rowsShown
    End If
    If aimRow >= 1 And aimRow <= mPanelOffset(mKeyPanel) Then
        mPanelOffset(mKeyPanel) = aimRow - 1
    End If
    Touch
End Sub

Private Function TransferPanelCount(ByVal panelIndex As Long) As Long
    EnsureTransferCollections
    TransferPanelCount = ItemsOfPanel(panelIndex).Count
End Function

' Clearable's button: a small muted circle with an x inside the face's
' right end (left of a combo's caret) while the field holds text.
Private Sub ApplyClearButton( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim clearShape As Shape
    Dim clearKey As String

    If ClearReserve() > 0 Then
        clearKey = PartsState(themeValue)
        If clearKey = mAppliedClearSig Then Exit Sub
        mAppliedClearSig = clearKey
        Set clearShape = EnsurePartShape(hostSheet, "cx", msoShapeOval)
        clearShape.Width = ClearButtonSize()
        clearShape.Height = ClearButtonSize()
        clearShape.Left = mLeft + mWidth - ClearReserve() - _
            IIf(mKind = KIND_COMBO, 16, 0) + 2
        clearShape.Top = mTop + (mHeight - ClearButtonSize()) / 2
        PaintPart clearShape, themeValue.MutedColor
        StyleGlyphText clearShape, ChrW(&H2715), themeValue.OnSurfaceColor, _
            ClearButtonSize() * 0.5, themeValue
        ShowPart clearShape, msoTrue
        mainShape.TextFrame2.MarginRight = FaceMarginRight()
    ElseIf LenB(mAppliedClearSig) > 0 Then
        mAppliedClearSig = vbNullString
        DropPart hostSheet, "cx"
        mainShape.TextFrame2.MarginRight = FaceMarginRight()
    End If
End Sub

' Under a float field: Validates' message in danger ink at the left, and
' with MaxLength the length against the cap at the right, both in a
' size below the field's.
Private Sub ApplyFieldNotes(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim noteSize As Double
    Dim noteKey As String

    noteSize = mFontSize
    If noteSize <= 0 Then noteSize = themeValue.BaseFontSize
    noteSize = noteSize - 2
    If LenB(ShownError()) > 0 And mVisible Then noteKey = PartsState(themeValue)
    SyncFieldNote hostSheet, themeValue, "me", noteKey, ShownError(), _
        themeValue.DangerColor, msoAlignLeft, noteSize, mAppliedMessageSig
    noteKey = vbNullString
    ' The count is a float field's: a cell's text is the cell's.
    If mMaxLength > 0 And mVisible And IsFloatField() Then noteKey = PartsState(themeValue)
    SyncFieldNote hostSheet, themeValue, "mc", noteKey, _
        Len(mText) & "/" & mMaxLength, themeValue.OnMutedColor, msoAlignRight, _
        noteSize, mAppliedCountSig
End Sub

' The width a badge takes: its bold text as measured and a little room,
' never narrower than it is tall or than the width it was given.
Private Function BadgeSpan() As Double
    Dim textSize As Double

    textSize = mFontSize
    If textSize <= 0 Then textSize = OwnerApp.Theme.BaseFontSize - 2
    BadgeSpan = WordsWidth(mText, OwnerApp.Theme.FontName, textSize, True) + 12
    If BadgeSpan < mHeight Then BadgeSpan = mHeight
    If BadgeSpan < mWidth Then BadgeSpan = mWidth
End Function

' BadgeText's pill: danger-colored on the top-right corner, ringed in the
' canvas color so it reads apart from the control under it.
Private Sub ApplyBadgePart(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim badgeKey As String
    Dim badgeShape As Shape
    Dim badgeSpanNow As Double

    If LenB(mBadgeText) = 0 And LenB(mAppliedBadgeSig) = 0 Then Exit Sub
    If LenB(mBadgeText) > 0 And mVisible Then
        badgeKey = PartsState(themeValue) & ":" & mBadgeText
    End If
    If badgeKey = mAppliedBadgeSig Then Exit Sub
    mAppliedBadgeSig = badgeKey
    If LenB(badgeKey) = 0 Then
        DropPart hostSheet, "bd"
        Exit Sub
    End If
    badgeSpanNow = WordsWidth(mBadgeText, themeValue.FontName, 9, True) + 10
    If badgeSpanNow < 16 Then badgeSpanNow = 16
    Set badgeShape = EnsurePartShape(hostSheet, "bd", msoShapeRoundedRectangle)
    On Error Resume Next
    badgeShape.Adjustments(1) = 0.5
    On Error GoTo 0
    PlacePart badgeShape, mLeft + mWidth - badgeSpanNow + 6, mTop - 7, badgeSpanNow, 16
    PaintPart badgeShape, themeValue.DangerColor, themeValue.CanvasColor, 1.5
    StyleTextPart badgeShape, mBadgeText, msoAlignCenter, 9, True, themeValue.OnPrimaryColor, _
        themeValue
    ShowPart badgeShape, msoTrue
End Sub

' The caption above the control and the hint below it, small text; the
' hint gives its place to a float field's message, and leaves room for
' a length count.
Private Sub ApplyAdornments(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim noteSize As Double
    Dim captionKey As String
    Dim hintKey As String

    If LenB(mCaptionText) = 0 And LenB(mAppliedCaptionSig) = 0 _
        And LenB(mHintText) = 0 And LenB(mAppliedHintSig) = 0 Then Exit Sub
    noteSize = mFontSize
    If noteSize <= 0 Then noteSize = themeValue.BaseFontSize
    noteSize = noteSize - 1
    If LenB(mCaptionText) > 0 And mVisible Then
        captionKey = PartsState(themeValue) & ":" & mCaptionText & ":" & CStr(mRequired)
    End If
    SyncFieldCaption hostSheet, themeValue, captionKey, noteSize
    If LenB(mHintText) > 0 And mVisible _
        And Not ((IsFloatField() Or IsPickKind()) And LenB(ShownError()) > 0) Then
        hintKey = PartsState(themeValue) & ":" & CStr(mMaxLength)
    End If
    SyncFieldNote hostSheet, themeValue, "fh", hintKey, mHintText, _
        themeValue.OnMutedColor, msoAlignLeft, noteSize - 1, mAppliedHintSig
End Sub

Private Sub SyncFieldCaption( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal captionKey As String, _
    ByVal noteSize As Double _
)
    Dim captionShape As Shape
    Dim captionWords As String
    Dim captionTop As Double

    If captionKey = mAppliedCaptionSig Then Exit Sub
    mAppliedCaptionSig = captionKey
    If LenB(captionKey) = 0 Then
        DropPart hostSheet, "fc"
        Exit Sub
    End If
    captionWords = mCaptionText
    If mRequired Then captionWords = captionWords & " *"
    Set captionShape = EnsurePartShape(hostSheet, "fc", msoShapeRectangle)
    captionTop = mTop - noteSize - 8
    If captionTop < 0 Then captionTop = 0
    PlacePart captionShape, mLeft, captionTop, mWidth, noteSize + 7
    PaintPart captionShape, -1
    StyleTextPart captionShape, captionWords, msoAlignLeft, noteSize, False, _
        ResolveDrawnInk(themeValue), themeValue, leftInset:=1, rightInset:=1, _
        textAnchor:=msoAnchorBottom
    If mRequired Then
        With captionShape.TextFrame2.TextRange
            .Characters(Len(captionWords), 1).Font.Fill.ForeColor.RGB = themeValue.DangerColor
        End With
    End If
    ShowPart captionShape, msoTrue
End Sub

' The Skeleton's muted fill at its pulse step: toward the surface and
' back over 1.4 seconds, in 16 steps; flat when motion is reduced.
Private Function SkeletonFill(ByVal themeValue As ReDimUI) As Long
    Dim stepNow As Long

    stepNow = PulseStep()
    mAppliedPulseStep = stepNow
    SkeletonFill = BlendRgb(themeValue.MutedColor, themeValue.SurfaceColor, _
        0.5 * (1 - Cos(6.2831853 * stepNow / 16)) * 0.6)
End Function

Private Function PulseStep() As Long
    If ReDimUI.MotionReduced Then Exit Function
    PulseStep = Int(((mPulseMs Mod 1400) / 1400) * 16)
End Function

' A Skeleton's text bars: evenly spaced, the last at 60 percent.
Private Sub ApplySkeletonBars(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim skeletonBar As Shape
    Dim barNo As Long
    Dim barPitch As Double
    Dim barFill As Long

    barFill = SkeletonFill(themeValue)
    If ExtrasCurrent(PartsState(themeValue) & ":" & CStr(mSkeletonLines) & _
        ":" & CStr(barFill)) Then Exit Sub
    If mSkeletonLines > 0 Then barPitch = mHeight / mSkeletonLines
    For barNo = 1 To mSkeletonLines
        Set skeletonBar = EnsurePartShape(hostSheet, "sk" & barNo, msoShapeRoundedRectangle)
        skeletonBar.Left = mLeft
        skeletonBar.Top = mTop + (barNo - 1) * barPitch + barPitch * 0.2
        skeletonBar.Height = barPitch * 0.6
        skeletonBar.Width = mWidth * IIf(barNo = mSkeletonLines And barNo > 1, 0.6, 1)
        PaintPart skeletonBar, barFill
        ShowPart skeletonBar, BoolToMso(mVisible)
    Next barNo
    ' Bars past the count are leftovers of a longer skeleton.
    For barNo = mSkeletonLines + 1 To mAppliedOptionCount
        DropPart hostSheet, "sk" & barNo
    Next barNo
    mAppliedOptionCount = mSkeletonLines
End Sub

' One note under the field, drawn for the state in noteKey; an empty key
' removes it. A note still there under the same key rewrites only words
' that changed, as a length count does on every key typed.
Private Sub SyncFieldNote( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal partName As String, _
    ByVal noteKey As String, _
    ByVal noteWords As String, _
    ByVal inkColor As Long, _
    ByVal textAlign As Long, _
    ByVal noteSize As Double, _
    ByRef appliedKey As String _
)
    Dim noteShape As Shape
    Dim fullKey As String
    Dim priorKey As String
    Dim partMade As Boolean

    If LenB(noteKey) > 0 Then fullKey = noteKey & Chr$(1) & noteWords
    If fullKey = appliedKey Then Exit Sub
    If LenB(fullKey) = 0 Then
        appliedKey = vbNullString
        DropPart hostSheet, partName
        Exit Sub
    End If
    priorKey = appliedKey
    appliedKey = fullKey
    Set noteShape = EnsurePartShape(hostSheet, partName, msoShapeRectangle, partMade)
    If Not partMade And Left$(priorKey, Len(noteKey) + 1) = noteKey & Chr$(1) Then
        noteShape.TextFrame2.TextRange.Text = noteWords
        Exit Sub
    End If
    noteShape.Left = mLeft
    noteShape.Top = mTop + mHeight + 1
    noteShape.Width = mWidth
    If partName = "fh" And mMaxLength > 0 Then noteShape.Width = mWidth - 44
    noteShape.Height = noteSize + 6
    PaintPart noteShape, -1
    StyleTextPart noteShape, noteWords, textAlign, noteSize, False, inkColor, themeValue, _
        leftInset:=2, rightInset:=2, textAnchor:=msoAnchorTop
    ShowPart noteShape, msoTrue
End Sub

' Points the clear button takes from the text, 0 while it is not shown.
' The face text's right margin: clear of the drop caret a select, date
' picker, or combo draws at its right end, and of the clear button while
' it shows.
Private Function FaceMarginRight() As Double
    FaceMarginRight = 6 + ClearReserve()
    Select Case mKind
        Case KIND_COMBO
            FaceMarginRight = FaceMarginRight + 16
        Case KIND_SELECT, KIND_DATE
            FaceMarginRight = FaceMarginRight + 12
    End Select
End Function

Private Function ClearReserve() As Double
    If mClearable And mVisible And mEnabled And LenB(mText) > 0 Then
        ClearReserve = ClearButtonSize() + 4
    End If
End Function

Private Function ClearButtonSize() As Double
    ClearButtonSize = mHeight - 4
    If ClearButtonSize > 16 Then ClearButtonSize = 16
End Function

' A click in a float field: the first focuses it (a combo also opens its
' list), and every click puts the caret at the character under the
' pointer. A second click on the same spot inside the Windows
' double-click time selects the word there.
Private Sub ClickField(ByVal hostApp As ReDimUI)
    Dim wasFocused As Boolean
    Dim hitPos As Long
    Dim nowMs As LongLong

    wasFocused = ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId)
    hitPos = PointerCaretIndex(wasFocused)
    If Not wasFocused Then FocusField hostApp
    nowMs = GetTickCount64()
    If hitPos >= 0 Then
        If wasFocused And Abs(hitPos - mLastFieldClickPos) <= 1 _
            And nowMs - mLastFieldClickMs <= GetDoubleClickTime() Then
            SelectWordAt hitPos
        Else
            mCaretPos = hitPos
            mSelAnchor = hitPos
        End If
    End If
    mLastFieldClickMs = nowMs
    mLastFieldClickPos = hitPos
    mLastEditKind = vbNullString
    mCaretOn = True
    mCaretAccumMs = 0
    Touch
End Sub

' The caret index the pointer points at, read from the face as drawn:
' the nearest character on the nearest line, before it or after it by
' which half the pointer is over. A focused face maps back through
' mFaceMap; an unfocused face is the text itself. -1 when unreadable,
' or when the pointer is off the face (a keyboard or scripted stand-in
' for the click, or a pointer that moved on), so the caret stays put.
Private Function PointerCaretIndex(ByVal focusedFace As Boolean) As Long
    Dim pointsX As Double
    Dim pointsY As Double
    Dim faceRange As Object
    Dim charCount As Long
    Dim idx As Long
    Dim boxLeft As Double
    Dim boxTop As Double
    Dim boxWidth As Double
    Dim boxHeight As Double
    Dim lineGap As Double
    Dim sideGap As Double
    Dim distance As Double
    Dim bestDistance As Double
    Dim bestChar As Long
    Dim afterChar As Boolean
    Dim textChar As Long

    PointerCaretIndex = -1
    If LenB(mText) = 0 Then
        PointerCaretIndex = 0
        Exit Function
    End If
    If Not PointerPoints(pointsX, pointsY) Then Exit Function
    If pointsX < mLeft - 4 Or pointsX > mLeft + mWidth + 4 _
        Or pointsY < mTop - 4 Or pointsY > mTop + mHeight + 4 Then
        Exit Function
    End If
    On Error GoTo Unreadable
    Set faceRange = OwnerApp.Sheet.Shapes(ShapeName).TextFrame2.TextRange
    charCount = faceRange.Length
    If charCount = 0 Then
        PointerCaretIndex = 0
        Exit Function
    End If
    bestDistance = 1E+30
    For idx = 1 To charCount
        With faceRange.Characters(idx, 1)
            boxLeft = .BoundLeft
            boxTop = .BoundTop
            boxWidth = .BoundWidth
            boxHeight = .BoundHeight
        End With
        lineGap = 0
        If pointsY < boxTop Then lineGap = boxTop - pointsY
        If pointsY > boxTop + boxHeight Then lineGap = pointsY - boxTop - boxHeight
        sideGap = 0
        If pointsX < boxLeft Then sideGap = boxLeft - pointsX
        If pointsX > boxLeft + boxWidth Then sideGap = pointsX - boxLeft - boxWidth
        ' The line decides first, the position along it second.
        distance = lineGap * 10000 + sideGap
        If distance < bestDistance Then
            bestDistance = distance
            bestChar = idx
            afterChar = (pointsX > boxLeft + boxWidth / 2)
        End If
    Next idx
    If Not focusedFace Then
        textChar = bestChar
        If textChar > Len(mText) Then textChar = Len(mText)
        PointerCaretIndex = IIf(afterChar, textChar, textChar - 1)
        Exit Function
    End If
    If bestChar > mFaceLength Then bestChar = mFaceLength
    textChar = mFaceMap(bestChar)
    If textChar > 0 Then
        PointerCaretIndex = IIf(afterChar, textChar, textChar - 1)
        Exit Function
    End If
    ' The bar or an ellipsis: the caret goes next to the nearest real
    ' character on the side the pointer is.
    For idx = bestChar - 1 To 1 Step -1
        If mFaceMap(idx) > 0 Then
            PointerCaretIndex = mFaceMap(idx)
            Exit Function
        End If
    Next idx
    For idx = bestChar + 1 To mFaceLength
        If mFaceMap(idx) > 0 Then
            PointerCaretIndex = mFaceMap(idx) - 1
            Exit Function
        End If
    Next idx
    PointerCaretIndex = 0
    Exit Function
Unreadable:
    PointerCaretIndex = -1
End Function

' Selects the word at or next to a caret index, as a double click does.
Private Sub SelectWordAt(ByVal atPos As Long)
    Dim wordFrom As Long
    Dim wordTo As Long

    wordFrom = atPos
    wordTo = atPos
    Do While wordFrom > 0
        If Not IsWordChar(Mid$(mText, wordFrom, 1)) Then Exit Do
        wordFrom = wordFrom - 1
    Loop
    Do While wordTo < Len(mText)
        If Not IsWordChar(Mid$(mText, wordTo + 1, 1)) Then Exit Do
        wordTo = wordTo + 1
    Loop
    mSelAnchor = wordFrom
    mCaretPos = wordTo
End Sub

' After any edit: OnInput now or once typing pauses, the key written as
' the typing goes with WritesLive, and a recheck while a validation
' message shows.
Private Sub NoteFieldEdit(ByVal hostApp As ReDimUI)
    If mValidationLive Then RunValidation hostApp
    If mWritesLive And LenB(mWritesToKey) > 0 Then
        If mLiveWriteMs <= 0 Then
            WriteLive hostApp
        Else
            mLiveDueMs = GetTickCount64() + mLiveWriteMs
        End If
    End If
    If LenB(mInputProc) = 0 Then Exit Sub
    If mDebounceMs <= 0 Then
        FireInput hostApp
    Else
        mInputDueMs = GetTickCount64() + mDebounceMs
    End If
End Sub

' WritesLive: the key takes the text typed so far.
Private Sub WriteLive(ByVal hostApp As ReDimUI)
    mLiveDueMs = 0
    If mText = mLiveWritten Then Exit Sub
    mLiveWritten = mText
    WriteFieldKey hostApp, mText
End Sub

Private Sub FireInput(ByVal hostApp As ReDimUI)
    mInputDueMs = 0
    If LenB(mInputProc) = 0 Then Exit Sub
    mInputReported = mText
    ReDimUI.RunHandlerAs hostApp, Me, mInputProc
End Sub

' A required SelectBox, DatePicker, or RadioGroup: ValidateAll checks
' that something is picked, and the message shows under the control.
Private Function ChecksPick() As Boolean
    If Not mRequired Then Exit Function
    ChecksPick = IsPickKind()
End Function

' A pick on a required control that showed its message checks again,
' which takes the message down.
Private Sub RecheckPick(ByVal hostApp As ReDimUI)
    If mValidationLive And ChecksPick() Then RunValidation hostApp
End Sub

' The message a float field shows: its validation's, else the one set
' from outside.
Private Function ShownError() As String
    If LenB(mValidationError) > 0 Then
        ShownError = mValidationError
    Else
        ShownError = mErrorText
    End If
End Function

' ValidateAll's fields: an enabled float field with Required or
' Validates that shows, or would once its panels show.
Friend Function TakesChecks(ByVal hostApp As ReDimUI) As Boolean
    If Not (IsFloatField() Or ChecksPick()) Or Not mEnabled Then Exit Function
    If Not mRequired And LenB(mValidateProc) = 0 Then Exit Function
    TakesChecks = Revealable(hostApp)
End Function

' Runs the commit's check on the text the field holds and shows the
' outcome. True when it passes.
Friend Function PassesChecks(ByVal hostApp As ReDimUI) As Boolean
    RunValidation hostApp
    Touch
    PassesChecks = (LenB(mValidationError) = 0)
End Function

' Whether the control shows, or would once each Tabs or Expander panel
' it sits on shows: False when it, or a stack or panel control holding
' it, is hidden in its own right.
Friend Function Revealable(ByVal hostApp As ReDimUI) As Boolean
    Dim holderValue As ReDimUI

    If Not mTabShut Then
        Revealable = mVisible
        Exit Function
    End If
    If Not mVisibleBeforeTab Then Exit Function
    If LenB(mStackId) > 0 Then
        Set holderValue = hostApp.PeekComponent(mStackId)
        If Not holderValue Is Nothing Then
            If Not holderValue.Revealable(hostApp) Then Exit Function
        End If
    End If
    If LenB(mTabOwnerId) > 0 Then
        Set holderValue = hostApp.PeekComponent(mTabOwnerId)
        If Not holderValue Is Nothing Then
            If Not holderValue.Revealable(hostApp) Then Exit Function
        End If
    End If
    Revealable = True
End Function

' Shows the panels the control sits on, outermost first: a Tabs control
' turns to its tab and an Expander opens, each writing its WritesTo
' state and firing nothing, as from code.
Friend Sub RevealPanels(ByVal hostApp As ReDimUI)
    Dim holderValue As ReDimUI

    If LenB(mStackId) > 0 Then
        Set holderValue = hostApp.PeekComponent(mStackId)
        If Not holderValue Is Nothing Then
            holderValue.RevealPanels hostApp
        End If
    End If
    If LenB(mTabOwnerId) = 0 Then Exit Sub
    Set holderValue = hostApp.PeekComponent(mTabOwnerId)
    If holderValue Is Nothing Then Exit Sub
    holderValue.RevealPanels hostApp
    holderValue.ShowPanel hostApp, mTabNumber
End Sub

Friend Sub ShowPanel(ByVal hostApp As ReDimUI, ByVal tabNumber As Long)
    If mKind = KIND_TABS Then
        SelectTab hostApp, tabNumber
    ElseIf mKind = KIND_EXPANDER Then
        If mChecked Then Exit Sub
        mChecked = True
        If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, True
        Touch
    End If
End Sub

' What Required shows: the message it was given, or the UI text.
Private Function RequiredWords() As String
    If LenB(mRequiredMessage) > 0 Then
        RequiredWords = mRequiredMessage
    Else
        RequiredWords = Phrase(UI_REQUIRED)
    End If
End Function

' Runs Validates' check on the text. A check that fails to run counts
' as a pass and goes to the app's error handler.
Private Sub RunValidation(ByVal hostApp As ReDimUI)
    Dim verdict As Variant
    Dim failure As String

    ' A required pick fails while nothing is picked; it has no text to
    ' check.
    If ChecksPick() Then
        If mValue = 0 Then
            mValidationError = RequiredWords()
            mValidationLive = True
        Else
            mValidationError = vbNullString
            mValidationLive = False
        End If
        Exit Sub
    End If
    ' Required speaks first: an empty text never reaches the check.
    If mRequired And LenB(Trim$(mText)) = 0 Then
        mValidationError = RequiredWords()
        mValidationLive = True
        Exit Sub
    End If
    If LenB(mValidateProc) = 0 Then
        mValidationError = vbNullString
        mValidationLive = False
        Exit Sub
    End If
    RdxHoldPump
    On Error GoTo CheckFailed
    verdict = Application.Run(mValidateProc, mText)
    On Error GoTo 0
    RdxReleasePump
    mValidationError = CStr(verdict)
    mValidationLive = (LenB(mValidationError) > 0)
    Exit Sub
CheckFailed:
    ' Named like any handler ReDim cannot run: the check and its field.
    failure = HandlerFailureText(Me, mValidateProc, Err.Number, Err.Description)
    On Error GoTo 0
    RdxReleasePump
    mValidationError = vbNullString
    mValidationLive = False
    hostApp.ReportAppError failure
End Sub

' The clear button: empties the field and leaves it focused for typing;
' a combo's list opens unfiltered, as after deleting the text by hand.
Private Sub ClearFieldText(ByVal hostApp As ReDimUI)
    If Not ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then
        FocusField hostApp, False
    End If
    ' Ctrl+Z brings the text back, as after deleting it by hand.
    If LenB(mText) > 0 Then RecordUndo "clear"
    mText = vbNullString
    mCaretPos = 0
    mSelAnchor = 0
    If mKind = KIND_COMBO Then
        mValue = 0
        OpenComboMatches
    End If
    NoteFieldEdit hostApp
    Touch
End Sub

' A combo's list opens, or stays open, on the items its text matches,
' from the top with no row highlighted, as after an edit to the text.
Private Sub OpenComboMatches()
    If Not mSelectOpen Then NoteListOpened
    mSelectOpen = True
    mFilterPristine = False
    mListOffset = 0
    mListHighlight = 0
End Sub

' A focused control that is not a text field wears a ring when its app
' asks for FocusRings: an accent outline three points outside its
' bounds. Float fields show focus on their own border. A focused control
' that turns hidden or disabled gives focus up here.
Private Sub ApplyFocusRing(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim ringOn As Boolean
    Dim ringShape As Shape
    Dim ringKey As String

    ' A control hidden or disabled while it has focus draws no ring; the
    ' flush lets its focus go once the draw is done (ReleaseLostFocus).
    ringOn = ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId)
    If ringOn Then ringOn = IsFocusable()
    If IsFloatField() Then Exit Sub
    If ringOn Then ringOn = OwnerApp.ShowsFocusRings
    If ringOn Then
        ringKey = PartsState(themeValue)
        If ringKey = mAppliedRingSig Then Exit Sub
        mAppliedRingSig = ringKey
        Set ringShape = EnsurePartShape(hostSheet, "fr", msoShapeRoundedRectangle)
        On Error Resume Next
        ringShape.Adjustments(1) = 0.12
        On Error GoTo 0
        PlacePart ringShape, mLeft - 3, mTop - 3, mWidth + 6, mHeight + 6
        PaintPart ringShape, -1, themeValue.PrimaryColor, 2
        ShowPart ringShape, msoTrue
    ElseIf LenB(mAppliedRingSig) > 0 Then
        mAppliedRingSig = vbNullString
        DropPart hostSheet, "fr"
    End If
End Sub

' The row a focused list's arrow keys have reached: a dotted outline in
' surface ink over the row, readable on the selection fill as well.
Private Sub SyncKeyCursor( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal showIt As Boolean, _
    ByVal cursorLeft As Double, _
    ByVal cursorTop As Double, _
    ByVal cursorWidth As Double, _
    ByVal cursorHeight As Double _
)
    Dim cursorShape As Shape
    Dim cursorKey As String

    If showIt Then
        cursorKey = PartsState(themeValue) & ":" & CStr(cursorLeft) & ":" & _
            CStr(cursorTop) & ":" & CStr(cursorWidth) & ":" & CStr(cursorHeight)
        If cursorKey = mAppliedKeyCursorSig Then Exit Sub
        mAppliedKeyCursorSig = cursorKey
        Set cursorShape = EnsurePartShape(hostSheet, "kr", msoShapeRoundedRectangle)
        PlacePart cursorShape, cursorLeft, cursorTop, cursorWidth, cursorHeight
        RoundCorners cursorShape, cursorHeight
        PaintPart cursorShape, -1, themeValue.OnSurfaceColor, 1.25
        cursorShape.Line.DashStyle = msoLineRoundDot
        ShowPart cursorShape, msoTrue
        cursorShape.ZOrder msoBringToFront
    ElseIf LenB(mAppliedKeyCursorSig) > 0 Then
        mAppliedKeyCursorSig = vbNullString
        DropPart hostSheet, "kr"
    End If
End Sub

' Every framework shape routes through the dispatcher, including kinds with
' no click behavior. A shape with a macro assigned runs it instead of being
' selected, so a plain click can never drag a modal card or any other piece
' of chrome out of position. Ctrl+click still selects for design work.
Private Sub ApplyBehavior(ByVal mainShape As Shape, ByVal hostSheet As Worksheet)
    Dim desiredAction As String

    ' The dispatcher lives in the workbook that holds this code, which an
    ' add-in's app on another workbook's sheet is not, and an apostrophe
    ' in its name doubles inside the quotes: "Bob's Budget.xlsm" made
    ' Excel refuse the OnAction, and every Render raised 1004.
    desiredAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!RdxDispatch"
    If (Not mAppliedValid And Not mThemeOnly) Or mAppliedOnAction <> desiredAction Then
        mainShape.OnAction = desiredAction
        mAppliedOnAction = desiredAction
    End If
End Sub

' Composite and control-backed widgets keep their extra pieces in sync here:
' the toggle knob, the progress fill, form control values, and the input
' cell's one-time formatting. Part geometry is synced unconditionally; the
' shapes are tiny and correctness beats caching for moving pieces.
Private Sub ApplyKindExtras( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Select Case mKind
        Case KIND_TOGGLE
            ApplyToggleKnob hostSheet, themeValue
            If LenB(mText) > 0 Or LenB(mAppliedToggleCaptionSig) > 0 Then
                ApplyToggleCaption hostSheet, themeValue
            End If
            mAppliedChecked = mChecked
        Case KIND_PROGRESS
            ' Tween loops repaint bars at frame rate; skip the fill
            ' part's shape writes when nothing about it would change.
            Dim progressSig As String
            progressSig = CStr(mValue) & "|" & CStr(ResolveFill(themeValue)) _
                & "|" & CStr(mVisible) & "|" & CStr(mLeft) & "|" & CStr(mTop) _
                & "|" & CStr(mWidth) & "|" & CStr(mHeight) & "|" & mAppliedOnAction
            If Not mAppliedValid Or mAppliedProgressSig <> progressSig Then
                ApplyProgressFill hostSheet, themeValue
                mAppliedProgressSig = progressSig
            End If
        Case KIND_INPUT
            If Not IsFloatField() Then ApplyInputCell hostSheet, themeValue
        Case KIND_COMBO
            If Not IsFloatField() Then ApplyInputCell hostSheet, themeValue
            ApplyComboParts hostSheet, themeValue
        Case KIND_SELECT
            ApplySelectParts hostSheet, themeValue
        Case KIND_TICKBOX
            ApplyTickBox mainShape, hostSheet, themeValue
        Case KIND_RADIO
            ApplyRadioGroup mainShape, hostSheet, themeValue
        Case KIND_TABS
            ApplyTabs mainShape, hostSheet, themeValue
        Case KIND_DATE
            ApplyListCaret hostSheet, themeValue, 14
            SyncCalendar hostSheet, themeValue
        Case KIND_TABLE
            ApplyTable hostSheet, themeValue
        Case KIND_STEPPER
            ApplyStepper mainShape, hostSheet, themeValue
        Case KIND_SLIDEBAR
            ApplySlideBar mainShape, hostSheet, themeValue
        Case KIND_TRANSFER
            ApplyTransferParts mainShape, hostSheet, themeValue
        Case KIND_CHECKLIST
            ApplyCheckListParts mainShape, hostSheet, themeValue
        Case KIND_TOAST
            If mSlideRemaining > 0 Then mainShape.Top = mTop + mSlideRemaining
            ApplyToastParts mainShape, hostSheet, themeValue
        Case KIND_SKELETON
            ApplySkeletonBars hostSheet, themeValue
        Case KIND_SPARKLINE
            ApplySparkline hostSheet, themeValue
    End Select
End Sub

' What a screen reader hears for a sparkline: how many values, the low
' and the high, and the last.
Private Function SparklineSummary() As String
    Dim lowValue As Double
    Dim highValue As Double

    If mSparkCount = 0 Then
        SparklineSummary = Phrase(UI_ALT_SPARKLINE_EMPTY)
        Exit Function
    End If
    SparkRange lowValue, highValue
    SparklineSummary = Phrase(UI_ALT_SPARKLINE, mSparkCount, lowValue, highValue, _
        mSparkValues(mSparkCount))
End Function

' The lowest and highest of a sparkline's values; it has at least one.
Private Sub SparkRange(ByRef lowValue As Double, ByRef highValue As Double)
    Dim pointNo As Long

    lowValue = mSparkValues(1)
    highValue = mSparkValues(1)
    For pointNo = 2 To mSparkCount
        If mSparkValues(pointNo) < lowValue Then lowValue = mSparkValues(pointNo)
        If mSparkValues(pointNo) > highValue Then highValue = mSparkValues(pointNo)
    Next pointNo
End Sub

' A sparkline's line, one polyline through its values scaled to its
' height, and a dot on the last value, drawn again only when the values,
' the place, the color, or the visibility changed. Equal values run
' along the middle; one value is a dot alone.
Private Sub ApplySparkline(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim inkRgb As Long
    Dim sparkKey As String
    Dim lowValue As Double
    Dim highValue As Double
    Dim pointNo As Long
    Dim coords() As Single
    Dim lineShape As Shape
    Dim dotShape As Shape
    Dim lineMade As Boolean
    Dim dotMade As Boolean

    ' A disabled line takes the muted ink: the muted fill all but vanished
    ' on the canvas.
    If mEnabled And Not mBusy Then
        inkRgb = ResolveFill(themeValue)
    Else
        inkRgb = themeValue.OnMutedColor
    End If
    sparkKey = PartsState(themeValue) & ":" & CStr(mSparkVersion) & ":" & CStr(inkRgb)
    If sparkKey = mAppliedSparkSig Then Exit Sub
    mAppliedSparkSig = sparkKey
    If mSparkCount = 0 Then
        DropPart hostSheet, "sl"
        DropPart hostSheet, "sd"
        Exit Sub
    End If
    SparkRange lowValue, highValue
    ReDim coords(1 To mSparkCount, 1 To 2)
    For pointNo = 1 To mSparkCount
        If mSparkCount = 1 Then
            coords(pointNo, 1) = mLeft + mWidth / 2
        Else
            coords(pointNo, 1) = mLeft + SPARK_DOT / 2 + _
                (mWidth - SPARK_DOT) * (pointNo - 1) / (mSparkCount - 1)
        End If
        If highValue > lowValue Then
            coords(pointNo, 2) = mTop + SPARK_DOT / 2 + (mHeight - SPARK_DOT) * _
                (highValue - mSparkValues(pointNo)) / (highValue - lowValue)
        Else
            coords(pointNo, 2) = mTop + mHeight / 2
        End If
    Next pointNo
    If mSparkCount > 1 Then
        ' The line is reshaped where it lies, so it keeps its place under
        ' an open list or dialog; only a line missing, or one Excel will
        ' not reshape, is made again.
        On Error Resume Next
        Set lineShape = hostSheet.Shapes(ShapeName & PART_SEPARATOR & "sl")
        On Error GoTo 0
        If Not lineShape Is Nothing Then
            If Not ReshapeLine(lineShape, coords, mSparkCount) Then
                DropPart hostSheet, "sl"
                Set lineShape = Nothing
            End If
        End If
        If lineShape Is Nothing Then
            Set lineShape = hostSheet.Shapes.AddPolyline(coords)
            lineShape.Name = ShapeName & PART_SEPARATOR & "sl"
            OwnerApp.NoteShapeDrawn lineShape.Name
            lineShape.Placement = xlFreeFloating
            lineShape.Fill.Visible = msoFalse
            lineMade = True
        End If
        lineShape.Line.Visible = msoTrue
        lineShape.Line.ForeColor.RGB = inkRgb
        lineShape.Line.Weight = 1.5
        lineShape.OnAction = mAppliedOnAction
        lineShape.Visible = BoolToMso(mVisible)
    Else
        DropPart hostSheet, "sl"
    End If
    Set dotShape = EnsurePartShape(hostSheet, "sd", msoShapeOval, dotMade)
    PlacePart dotShape, coords(mSparkCount, 1) - SPARK_DOT / 2, _
        coords(mSparkCount, 2) - SPARK_DOT / 2, SPARK_DOT, SPARK_DOT
    dotShape.Fill.Visible = msoTrue
    dotShape.Fill.ForeColor.RGB = inkRgb
    dotShape.OnAction = mAppliedOnAction
    dotShape.Visible = BoolToMso(mVisible)
    ' A line made after the dot comes under it; a part made now lands on
    ' top of everything, so a dialog up now goes back above it.
    If lineMade Then dotShape.ZOrder msoBringToFront
    If lineMade Or dotMade Then
        If OwnerApp.ModalUp Then OwnerApp.RaiseModalZOrder
    End If
End Sub

' Moves a line's points to new places, adding or removing points at the
' end to match the count; False when Excel refuses the edit.
Private Function ReshapeLine( _
    ByVal lineShape As Shape, _
    ByRef coords() As Single, _
    ByVal pointTotal As Long _
) As Boolean
    Dim nodeTotal As Long
    Dim pointNo As Long

    On Error GoTo Refused
    nodeTotal = lineShape.Nodes.Count
    Do While nodeTotal < pointTotal
        lineShape.Nodes.Insert nodeTotal, msoSegmentLine, msoEditingAuto, _
            coords(nodeTotal + 1, 1), coords(nodeTotal + 1, 2)
        nodeTotal = nodeTotal + 1
    Loop
    Do While nodeTotal > pointTotal
        lineShape.Nodes.Delete nodeTotal
        nodeTotal = nodeTotal - 1
    Loop
    For pointNo = 1 To pointTotal
        lineShape.Nodes.SetPosition pointNo, coords(pointNo, 1), coords(pointNo, 2)
    Next pointNo
    ReshapeLine = True
Refused:
End Function

' A toast's tone from its variant: none unless a variant builder ran;
' Primary reads as information.
Private Function ToastIcon() As String
    If Not mVariantChosen Then Exit Function
    Select Case mStyleVariant
        Case VARIANT_PRIMARY
            ToastIcon = ChrW(&H2139)
        Case VARIANT_SUCCESS
            ToastIcon = ChrW(&H2713)
        Case VARIANT_WARNING
            ToastIcon = ChrW(&H26A0)
        Case VARIANT_DANGER
            ToastIcon = ChrW(&H2715)
    End Select
End Function

Private Function ToastToneColor(ByVal themeValue As ReDimUI) As Long
    Select Case mStyleVariant
        Case VARIANT_SUCCESS
            ToastToneColor = themeValue.SuccessColor
        Case VARIANT_WARNING
            ToastToneColor = themeValue.WarningColor
        Case VARIANT_DANGER
            ToastToneColor = themeValue.DangerColor
        Case Else
            ToastToneColor = themeValue.PrimaryColor
    End Select
End Function

' The card fitted to its message, the tone's icon color and edge, the
' close button, and the action button, placed at the toast's current
' visual top; the pump carries them through the slide and the fade from
' there. The card fits first, so the buttons sit on its final edges.
Private Sub ApplyToastParts( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim visualTop As Double
    Dim closeButton As Shape
    Dim actionButton As Shape
    Dim actionWidth As Double
    Dim resolvedSize As Double

    visualTop = mTop + mSlideRemaining
    If ExtrasCurrent(ToastPartsKey(themeValue, visualTop)) Then Exit Sub
    resolvedSize = mFontSize
    If resolvedSize <= 0 Then resolvedSize = themeValue.BaseFontSize
    ' Margins keep the words clear of the buttons; the icon's tab stop
    ' is set before the fit, since it moves where the words begin.
    mainShape.TextFrame2.MarginLeft = 8
    If LenB(mToastActionLabel) > 0 Then
        ' Sized from the label as measured in bold, as it draws; ink in
        ' surface text, since the accent does not reach 4.5:1 as text on
        ' every theme's surface.
        actionWidth = WordsWidth(mToastActionLabel, themeValue.FontName, resolvedSize - 1, _
            True) + 20
        mainShape.TextFrame2.MarginRight = PAGER_TARGET + 11 + actionWidth
    Else
        mainShape.TextFrame2.MarginRight = PAGER_TARGET + 6
    End If
    If LenB(ToastIcon()) > 0 Then
        With mainShape.TextFrame2.TextRange.ParagraphFormat.TabStops
            If .Count = 0 Then .Add msoTabStopLeft, 18
        End With
    End If
    FitToastCard mainShape
    ' The fit lifts the tray when a tall top card would end below the window.
    If Abs(mTop + mSlideRemaining - visualTop) > 0.01 Then
        visualTop = mTop + mSlideRemaining
        mainShape.Top = visualTop
    End If
    If LenB(ToastIcon()) > 0 Then
        mainShape.Line.ForeColor.RGB = ToastToneColor(themeValue)
        mainShape.Line.Weight = 1.5
        mainShape.TextFrame2.TextRange.Characters(1, 1).Font.Fill.ForeColor.RGB = _
            ToastToneColor(themeValue)
    End If

    Set closeButton = EnsurePartShape(hostSheet, "tx", msoShapeRectangle)
    PlacePart closeButton, mLeft + mWidth - PAGER_TARGET - 3, visualTop + 3, PAGER_TARGET, _
        PAGER_TARGET
    PaintPart closeButton, ResolveSurfaceFill(themeValue)
    StyleGlyphText closeButton, ChrW(&H2715), themeValue.OnMutedColor, 8, _
        themeValue
    ShowPart closeButton, BoolToMso(mVisible)

    If LenB(mToastActionLabel) > 0 Then
        Set actionButton = EnsurePartShape( _
            hostSheet, "ta", msoShapeRoundedRectangle)
        PlacePart actionButton, mLeft + mWidth - PAGER_TARGET - 7 - actionWidth, _
            visualTop + (mHeight - 22) / 2, actionWidth, 22
        PaintPart actionButton, ResolveSurfaceFill(themeValue), _
            IIf(mToastActionBorder >= 0, mToastActionBorder, themeValue.PrimaryColor), 1
        StyleGlyphText actionButton, mToastActionLabel, _
            themeValue.OnSurfaceColor, resolvedSize - 1, themeValue
        ShowPart actionButton, BoolToMso(mVisible)
    End If
    ' The fit may have resized the card: record the state the parts now
    ' match, so the next apply skips them.
    mAppliedExtrasSig = ToastPartsKey(themeValue, visualTop)
End Sub

Private Function ToastPartsKey(ByVal themeValue As ReDimUI, ByVal visualTop As Double) As String
    ToastPartsKey = PartsState(themeValue) & ":" & ToastIcon() & ":" & mToastActionLabel & _
        ":" & CStr(mToastActionBorder) & ":" & CStr(visualTop) & ":" & CStr(mToastMinWidth) & _
        ":" & CStr(mToastMaxWidth) & ":" & CStr(mToastMaxHeight) & Chr$(2) & ResolveText()
End Function

' The card fits its message: as wide as the words need between MinWidth
' and MaxWidth, and no wider than the window's room to the right, then
' as tall as the words wrapped at that width, from one line's height to
' MaxHeight, where a longer message ends in an ellipsis. A change of
' height restacks the tray once the flush ends.
Private Sub FitToastCard(ByVal cardShape As Shape)
    Dim minWide As Double
    Dim maxWide As Double
    Dim maxTall As Double
    Dim fitWidth As Double
    Dim fitHeight As Double
    Dim viewLeft As Double
    Dim viewTop As Double
    Dim viewWidth As Double
    Dim viewHeight As Double
    Dim priorHeight As Double
    Dim inkRgb As Long
    Dim viewKnown As Boolean
    Dim overflow As Double
    Dim anchorLeft As Double
    Dim anchorTop As Double

    ' A message an earlier fit cut short gets its words back before the
    ' measure, so a cap raised or a card widened after the toast drew
    ' shows the words there is now room for.
    If mToastTextCut Then
        With cardShape.TextFrame2.TextRange
            inkRgb = .Characters(.Length, 1).Font.Fill.ForeColor.RGB
            .Text = ResolveText()
            .Font.Fill.ForeColor.RGB = inkRgb
        End With
        mToastTextCut = False
    End If
    minWide = mToastMinWidth
    If minWide <= 0 Then minWide = TOAST_WIDTH
    maxWide = mToastMaxWidth
    If maxWide <= 0 Then maxWide = TOAST_WIDTH
    ' Behind another sheet the window is unknown: the card takes the width
    ' it asks for, and fits again once its sheet is in front.
    viewKnown = OwnerApp.ResolveViewport(viewLeft, viewTop, viewWidth, viewHeight)
    mToastFitBlind = Not viewKnown
    If viewKnown And mLeft + maxWide > viewLeft + viewWidth - 12 Then
        maxWide = viewLeft + viewWidth - 12 - mLeft
    End If
    If maxWide < minWide Then maxWide = minWide
    maxTall = mToastMaxHeight
    If maxTall <= 0 Then maxTall = TOAST_MAX_HEIGHT
    If maxTall < TOAST_MIN_HEIGHT Then maxTall = TOAST_MIN_HEIGHT
    ' A rounded card lays its words out inside a frame inset by its corner
    ' radius times 0.2929 (Office's preset geometry), and the radius is a
    ' share of the shorter side, so the corner is held at TOAST_CORNER
    ' points: the inset stays put however tall the card grows.
    With cardShape.TextFrame2
        .WordWrap = msoFalse
        fitWidth = .TextRange.BoundWidth + .MarginLeft + .MarginRight + TOAST_TEXT_INSET * 2 + 1
        If fitWidth < minWide Then fitWidth = minWide
        If fitWidth > maxWide Then fitWidth = maxWide
        cardShape.Width = fitWidth
        HoldToastCorner cardShape
        .WordWrap = msoTrue
        fitHeight = .TextRange.BoundHeight + .MarginTop + .MarginBottom + TOAST_TEXT_INSET * 2 + 6
        If fitHeight > maxTall Then
            ShortenToastText cardShape, maxTall
            fitHeight = maxTall
        End If
    End With
    If fitHeight < TOAST_MIN_HEIGHT Then fitHeight = TOAST_MIN_HEIGHT
    ' The tray's top card was placed for one line of text. A taller one
    ' that would end below the window lifts the tray, unless a ToastTray
    ' anchor holds it where it is.
    If viewKnown And Abs(mTop - mToastOriginTop) < 0.01 Then
        overflow = mToastOriginTop + fitHeight + 8 - (viewTop + viewHeight)
        If overflow > 0.01 Then
            If Not OwnerApp.ToastTrayOrigin(anchorLeft, anchorTop) Then
                mToastOriginTop = mToastOriginTop - overflow
                If mToastOriginTop < viewTop + 8 Then mToastOriginTop = viewTop + 8
                mTop = mToastOriginTop
                OwnerApp.RecordToastRail mLeft, mToastOriginTop
            End If
        End If
    End If
    priorHeight = mHeight
    mWidth = fitWidth
    mHeight = fitHeight
    cardShape.Height = fitHeight
    HoldToastCorner cardShape
    If Abs(fitHeight - priorHeight) > 0.01 Then OwnerApp.NoteToastResized
End Sub

Private Sub HoldToastCorner(ByVal cardShape As Shape)
    Dim shortSide As Double

    shortSide = cardShape.Width
    If cardShape.Height < shortSide Then shortSide = cardShape.Height
    If shortSide <= 0 Then Exit Sub
    On Error Resume Next
    cardShape.Adjustments(1) = TOAST_CORNER / shortSide
    On Error GoTo 0
End Sub

' Cuts a message that runs past MaxHeight back to the lines that fit,
' the last word giving way to an ellipsis. The words keep their ink.
Private Sub ShortenToastText(ByVal cardShape As Shape, ByVal maxTall As Double)
    Dim lineTotal As Long
    Dim fitLines As Long
    Dim keptWords As String
    Dim cutAt As Long
    Dim inkRgb As Long
    Dim trims As Long

    With cardShape.TextFrame2
        lineTotal = .TextRange.Lines.Count
        If lineTotal < 2 Then Exit Sub
        fitLines = Int((maxTall - .MarginTop - .MarginBottom - TOAST_TEXT_INSET * 2 - 6) / _
            (.TextRange.BoundHeight / lineTotal))
        If fitLines < 1 Then fitLines = 1
        If fitLines >= lineTotal Then Exit Sub
        keptWords = .TextRange.Text
        With .TextRange.Lines(fitLines)
            keptWords = RTrim$(Left$(keptWords, .Start + .Length - 1))
        End With
        cutAt = InStrRev(keptWords, " ")
        If cutAt > Len(keptWords) \ 2 Then keptWords = RTrim$(Left$(keptWords, cutAt - 1))
        inkRgb = .TextRange.Characters(.TextRange.Length, 1).Font.Fill.ForeColor.RGB
        .TextRange.Text = keptWords & ChrW(8230)
        ' With no word to give way, as in a long path, the ellipsis can
        ' wrap to a line of its own; letters give way until it fits.
        Do While .TextRange.Lines.Count > fitLines And Len(keptWords) > 1 And trims < 12
            keptWords = Left$(keptWords, Len(keptWords) - 1)
            .TextRange.Text = keptWords & ChrW(8230)
            trims = trims + 1
        Loop
        .TextRange.Font.Fill.ForeColor.RGB = inkRgb
    End With
    mToastTextCut = True
End Sub

' Carries the close and action buttons with the toast's slide and fade.
Private Sub TrackToastParts(ByVal hostSheet As Worksheet)
    Dim visualTop As Double

    visualTop = mTop + mSlideRemaining
    On Error Resume Next
    hostSheet.Shapes(ShapeName & PART_SEPARATOR & "tx").Top = visualTop + 3
    hostSheet.Shapes(ShapeName & PART_SEPARATOR & "ta").Top = _
        visualTop + (mHeight - 22) / 2
    If mToastExiting Then
        FadeToastPart hostSheet, "tx"
        FadeToastPart hostSheet, "ta"
    End If
    On Error GoTo 0
End Sub

Private Sub FadeToastPart(ByVal hostSheet As Worksheet, ByVal partName As String)
    On Error Resume Next
    With hostSheet.Shapes(ShapeName & PART_SEPARATOR & partName)
        .Fill.Transparency = 1 - mExitRemaining
        .Line.Transparency = 1 - mExitRemaining
        .TextFrame2.TextRange.Font.Fill.Transparency = 1 - mExitRemaining
    End With
    On Error GoTo 0
End Sub

' A text part's words and their look: insets (none above and below by
' default), an anchor, no wrapping, the words and their alignment, and
' the theme's font at a size, weight, and ink.
Private Sub StyleTextPart( _
    ByVal wordsShape As Shape, _
    ByVal partWords As String, _
    ByVal textAlign As MsoParagraphAlignment, _
    ByVal textSize As Double, _
    ByVal wordsBold As Boolean, _
    ByVal inkColor As Long, _
    ByVal themeValue As ReDimUI, _
    Optional ByVal leftInset As Single = 0, _
    Optional ByVal rightInset As Single = 0, _
    Optional ByVal yInset As Single = 0, _
    Optional ByVal textAnchor As MsoVerticalAnchor = msoAnchorMiddle _
)
    With wordsShape.TextFrame2
        .MarginLeft = leftInset
        .MarginRight = rightInset
        .MarginTop = yInset
        .MarginBottom = yInset
        .VerticalAnchor = textAnchor
        .WordWrap = msoFalse
        .TextRange.Text = partWords
        .TextRange.ParagraphFormat.Alignment = textAlign
        With .TextRange.Font
            .Name = themeValue.FontName
            .Size = textSize
            .Bold = BoolToMso(wordsBold)
            .Fill.ForeColor.RGB = inkColor
        End With
    End With
End Sub

Private Sub StyleGlyphText( _
    ByVal glyphShape As Shape, _
    ByVal glyph As String, _
    ByVal inkColor As Long, _
    ByVal glyphSize As Double, _
    ByVal themeValue As ReDimUI _
)
    StyleTextPart glyphShape, glyph, msoAlignCenter, glyphSize, True, inkColor, themeValue
End Sub

Private Sub StyleCaptionPart( _
    ByVal captionShape As Shape, _
    ByVal captionText As String, _
    ByVal themeValue As ReDimUI _
)
    Dim resolvedSize As Double

    resolvedSize = mFontSize
    If resolvedSize <= 0 Then resolvedSize = themeValue.BaseFontSize
    PaintPart captionShape, -1
    StyleTextPart captionShape, captionText, msoAlignLeft, resolvedSize, mFontBold, _
        ResolveDrawnInk(themeValue), themeValue, leftInset:=2
End Sub

Private Function ResolveDrawnInk(ByVal themeValue As ReDimUI) As Long
    If mEnabled Then
        ResolveDrawnInk = themeValue.OnSurfaceColor
    Else
        ResolveDrawnInk = themeValue.OnMutedColor
    End If
End Function

' The state every composite part depends on: theme, geometry, visibility,
' enablement, and font. Kinds append their own state to it.
Private Function PartsState(ByVal themeValue As ReDimUI) As String
    PartsState = CStr(themeValue.ThemeRevision) & ":" & CStr(mLeft) & ":" & _
        CStr(mTop) & ":" & CStr(mWidth) & ":" & CStr(mHeight) & ":" & _
        CStr(mVisible) & ":" & CStr(mEnabled) & ":" & CStr(mFontSize) & _
        ":" & CStr(mFontBold) & ":" & mAppliedOnAction
End Function

' True when the kind's extra parts were last written for exactly this
' state, so every part write can be skipped; otherwise records the state
' and returns False. Render forgets it, so an explicit render rewrites.
Private Function ExtrasCurrent(ByVal partsKey As String) As Boolean
    If mAppliedValid And partsKey = mAppliedExtrasSig Then
        ExtrasCurrent = True
    Else
        mAppliedExtrasSig = partsKey
    End If
End Function

Friend Sub ForgetExtrasSignature()
    mAppliedExtrasSig = vbNullString
    mFollowPending = True
End Sub

' Every part key dropped, so the next apply rewrites every part: for a
' main shape recreated from scratch and for teardown.
Friend Sub ForgetPartSignatures()
    mAppliedExtrasSig = vbNullString
    mAppliedListSig = vbNullString
    mAppliedProgressSig = vbNullString
    mAppliedTransferSig = vbNullString
    mAppliedCheckSig = vbNullString
    mAppliedCheckHeaderSig = vbNullString
    ' Parts that may or may not exist read as unknown, which forces one
    ' redraw when needed and one delete when not.
    mAppliedPagerUpSig = "?"
    mAppliedPagerDownSig = "?"
    mAppliedEmptyRowSig = "?"
    mAppliedHeaderLeftSig = vbNullString
    mAppliedHeaderRightSig = vbNullString
    mAppliedScrollLeftSig = "?"
    mAppliedScrollRightSig = "?"
    ' Focus and clear parts start absent: probing for them on every new
    ' control's first draw cost a failed lookup each, for parts only a
    ' focused or typed-in control ever has.
    mAppliedRingSig = vbNullString
    mAppliedKeyCursorSig = vbNullString
    mAppliedClearSig = vbNullString
    mAppliedToggleCaptionSig = vbNullString
    mAppliedRowScrollSig = vbNullString
    mAppliedMoveInkSig = vbNullString
    Erase mAppliedRowStates
    Erase mAppliedLeftRowStates
    Erase mAppliedRightRowStates
    Erase mAppliedTableRowStates
    Erase mAppliedTableHeadStates
    mAppliedTableFootSig = "?"
    mAppliedSparkSig = vbNullString
    mGlidePart = vbNullString
    mAppliedIndicatorTab = 0
    ' An Image's picture is its main shape's fill, which a shape made
    ' anew lacks.
    mAppliedImageSource = vbNullString
End Sub

' Box at the left edge, check glyph inside it when checked, caption filling
' the remainder. Both pieces click-toggle through the dispatcher. Its
' frame (place, look, words) draws both; otherwise the box keeps a key of
' its check and the pointer's look in row state 1, so a hover restyles
' only the box's edge and fill, and a click its glyph as well.
Private Sub ApplyTickBox( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim captionShape As Shape
    Dim boxSize As Double
    Dim boxKey As String

    boxSize = mHeight - 2
    If boxSize > 16 Then boxSize = 16
    If boxSize < 10 Then boxSize = 10
    ' The box is a check list row's box with the face as its pointer part.
    boxKey = CStr(mChecked) & ":" & CStr(PointerLookCode(vbNullString))
    If Not ExtrasCurrent(PartsState(themeValue) & ":" & mText & ":" & mAccessKey) Then
        ReDim mAppliedRowStates(1 To 1)
        StyleCheckBoxFace mainShape, boxSize, mTop, mHeight, themeValue, mChecked, mChecked, _
            vbNullString
        Set captionShape = EnsurePartShape(hostSheet, "lbl", msoShapeRectangle)
        PlacePart captionShape, mLeft + boxSize + 6, mTop - 1, mWidth - boxSize - 6, mHeight + 2
        StyleCaptionPart captionShape, mText, themeValue
        If LenB(mAccessKey) > 0 Or LenB(mAppliedAccessKey) > 0 Then
            MarkAccessKey captionShape, mText
        End If
        ShowPart captionShape, BoolToMso(mVisible)
    ElseIf Left$(boxKey, InStr(boxKey, ":")) <> _
        Left$(mAppliedRowStates(1), InStr(mAppliedRowStates(1), ":")) Then
        StyleCheckBoxState mainShape, boxSize, themeValue, mChecked, mChecked, vbNullString
    ElseIf boxKey <> mAppliedRowStates(1) Then
        StyleCheckBoxEdge mainShape, themeValue, mChecked, vbNullString
    End If
    mAppliedRowStates(1) = boxKey
    mAppliedChecked = mChecked
End Sub

' A Tabs control: a rule along its foot, one tab per item sized to its
' text as measured in bold, as the tab shown draws it, so no tab changes
' width with the one shown (equal shares when the texts need more than
' the width, cut short with an ellipsis where they do not fit), and an
' accent bar under the tab shown. The strip's frame (its place, look, and
' tab texts) draws every tab afresh when it changes; otherwise each tab
' keeps a key of whether it shows and its fill under the pointer, so a
' hover or another tab shown rewrites only the tabs it touches.
Private Sub ApplyTabs( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim tabTotal As Long
    Dim tabNow As Long
    Dim textSize As Double
    Dim tabWidths() As Double
    Dim widthSum As Double
    Dim tabLeft As Double
    Dim idx As Long
    Dim tabShape As Shape
    Dim accentBar As Shape
    Dim tabFill As Long
    Dim tabInk As Long
    Dim tabWords As String
    Dim barMade As Boolean
    Dim barWidth As Double
    Dim glideBase As String
    Dim tabMade As Boolean
    Dim fullPass As Boolean
    Dim tabKey As String
    Dim priorKey As String

    tabTotal = ItemCount
    tabNow = ShownTab()
    glideBase = PartsState(themeValue) & ":" & CStr(mItemsVersion)
    fullPass = Not ExtrasCurrent(glideBase)
    textSize = mFontSize
    If textSize <= 0 Then textSize = themeValue.BaseFontSize
    If tabTotal > 0 Then ReDim tabWidths(1 To tabTotal)
    If fullPass Then
        PlacePart mainShape, mLeft, mTop + mHeight - 1, mWidth, 1
        PaintPart mainShape, themeValue.BorderColor
        mainShape.Visible = BoolToMso(mVisible)
        Erase mAppliedRowStates
        If tabTotal > 0 Then
            EnsureItemTexts
            ReDim mTabRights(1 To tabTotal)
            ReDim mAppliedRowStates(1 To tabTotal)
            For idx = 1 To tabTotal
                tabWidths(idx) = WordsWidth(mItemTexts(idx), themeValue.FontName, textSize, _
                    True) + 24
                widthSum = widthSum + tabWidths(idx)
            Next idx
            If widthSum > mWidth Then
                For idx = 1 To tabTotal
                    tabWidths(idx) = mWidth / tabTotal
                Next idx
            End If
            For idx = 1 To tabTotal
                tabLeft = tabLeft + tabWidths(idx)
                mTabRights(idx) = tabLeft
            Next idx
        End If
    Else
        ' The widths the frame was drawn with.
        For idx = 1 To tabTotal
            tabWidths(idx) = mTabRights(idx)
            If idx > 1 Then tabWidths(idx) = tabWidths(idx) - mTabRights(idx - 1)
        Next idx
    End If
    For idx = 1 To tabTotal
        ' Clear on the surface, tinted while the pointer is over it.
        tabFill = PointerTint(themeValue.SurfaceColor, themeValue.OnSurfaceColor, _
            "tab" & idx)
        If tabFill = themeValue.SurfaceColor Then tabFill = -1
        tabKey = CStr(idx = tabNow) & ":" & CStr(tabFill)
        priorKey = mAppliedRowStates(idx)
        If tabKey = priorKey Then GoTo TabDrawn
        mAppliedRowStates(idx) = tabKey
        Set tabShape = EnsurePartShape(hostSheet, "tb" & idx, msoShapeRoundedRectangle, tabMade)
        If idx = tabNow And mEnabled Then
            tabInk = themeValue.OnSurfaceColor
        Else
            tabInk = themeValue.OnMutedColor
        End If
        If LenB(priorKey) > 0 And Not tabMade Then
            ' Drawn under this frame: its fill when the pointer came or went,
            ' and its words' weight and ink when the tab shown moved.
            If Mid$(priorKey, InStr(priorKey, ":")) <> Mid$(tabKey, InStr(tabKey, ":")) Then
                PaintPart tabShape, tabFill
            End If
            If Left$(priorKey, InStr(priorKey, ":")) <> Left$(tabKey, InStr(tabKey, ":")) Then
                With tabShape.TextFrame2.TextRange.Font
                    .Bold = BoolToMso(idx = tabNow)
                    .Fill.ForeColor.RGB = tabInk
                End With
            End If
            GoTo TabDrawn
        End If
        ' The foot stays clear for the rule and the accent bar.
        PlacePart tabShape, mLeft + mTabRights(idx) - tabWidths(idx), mTop, tabWidths(idx), _
            mHeight - 3
        RoundCorners tabShape, mHeight - 3
        PaintPart tabShape, tabFill
        tabWords = FitWordsToWidth(OneLineWords(ItemAt(idx)), tabWidths(idx) - 8, _
            themeValue.FontName, textSize, True)
        StyleTextPart tabShape, tabWords, msoAlignCenter, textSize, (idx = tabNow), tabInk, _
            themeValue, leftInset:=4, rightInset:=4
        ShowPart tabShape, BoolToMso(mVisible)
TabDrawn:
    Next idx
    If tabNow >= 1 Then
        If Not fullPass And tabNow = mAppliedIndicatorTab Then GoTo BarDrawn
        Set accentBar = EnsurePartShape(hostSheet, "ti", msoShapeRoundedRectangle, barMade)
        barWidth = tabWidths(tabNow) - 16
        If barWidth < 8 Then barWidth = 8
        ' Another tab shown on a strip drawn in place already glides the
        ' bar over to it.
        PlaceGliding accentBar, "ti", _
            mLeft + mTabRights(tabNow) - tabWidths(tabNow) + (tabWidths(tabNow) - barWidth) / 2, _
            barWidth, Not barMade And mAppliedValid And mAppliedIndicatorTab >= 1 _
            And mAppliedIndicatorTab <> tabNow And glideBase = mAppliedGlideBase
        mAppliedGlideBase = glideBase
        mAppliedIndicatorTab = tabNow
        If Not (fullPass Or barMade) Then GoTo BarDrawn
        accentBar.Top = mTop + mHeight - 3
        accentBar.Height = 3
        accentBar.Fill.Visible = msoTrue
        If mEnabled Then
            accentBar.Fill.ForeColor.RGB = themeValue.PrimaryColor
        Else
            accentBar.Fill.ForeColor.RGB = themeValue.OnMutedColor
        End If
        accentBar.Line.Visible = msoFalse
        ShowPart accentBar, BoolToMso(mVisible)
BarDrawn:
    Else
        DropPart hostSheet, "ti"
        If mGlidePart = "ti" Then mGlidePart = vbNullString
        mAppliedIndicatorTab = 0
    End If
    ' Tabs past the count are leftovers of a longer strip.
    For idx = tabTotal + 1 To mAppliedOptionCount
        DropPart hostSheet, "tb" & idx
    Next idx
    mAppliedOptionCount = tabTotal
End Sub

' Sets the column count, keeping the cells and headers of the columns
' that remain. Formats and widths belong to column numbers and outlive
' their columns: given before the columns come, as a builder chain gives
' them, or on columns a narrower table let go, they wait for them.
Private Sub ResizeTableColumns(ByVal columnTotal As Long)
    Dim keptCells() As Variant
    Dim rowNo As Long
    Dim colNo As Long

    If columnTotal < 0 Then columnTotal = 0
    If columnTotal = mTableCols Then Exit Sub
    ' A sort on a column that went sorts nothing, either way.
    If mSortColumn > columnTotal Then
        mSortColumn = 0
        mSortDescending = False
    End If
    If columnTotal = 0 Then
        mTableCols = 0
        mTableRows = 0
        Erase mTableCells
        Exit Sub
    End If
    If mTableRows > 0 Then
        ReDim keptCells(1 To columnTotal, 1 To mTableRows)
        For rowNo = 1 To mTableRows
            For colNo = 1 To columnTotal
                If colNo <= mTableCols Then keptCells(colNo, rowNo) = mTableCells(colNo, rowNo)
            Next colNo
        Next rowNo
        mTableCells = keptCells
    Else
        ReDim mTableCells(1 To columnTotal, 1 To 4)
    End If
    If mTableCols = 0 Then
        ReDim mTableHeads(1 To columnTotal)
    Else
        ReDim Preserve mTableHeads(1 To columnTotal)
    End If
    HoldColumnSettings columnTotal
    mTableCols = columnTotal
End Sub

' Room in the formats and widths for columnTotal columns, keeping what
' is set; they never shrink.
Private Sub HoldColumnSettings(ByVal columnTotal As Long)
    Dim heldTotal As Long

    heldTotal = HeldColumnSettings()
    If heldTotal >= columnTotal Then Exit Sub
    If heldTotal = 0 Then
        ReDim mColumnFormats(1 To columnTotal)
        ReDim mColumnPoints(1 To columnTotal)
    Else
        ReDim Preserve mColumnFormats(1 To columnTotal)
        ReDim Preserve mColumnPoints(1 To columnTotal)
    End If
End Sub

' How many columns the formats and widths hold settings for, 0 before any.
Private Function HeldColumnSettings() As Long
    On Error Resume Next
    HeldColumnSettings = UBound(mColumnPoints)
    On Error GoTo 0
End Function

' Room for at least rowsWanted rows, doubling so appends stay cheap.
Private Sub EnsureTableRoom(ByVal rowsWanted As Long)
    Dim rowsHeld As Long

    rowsHeld = UBound(mTableCells, 2)
    If rowsHeld >= rowsWanted Then Exit Sub
    Do While rowsHeld < rowsWanted
        rowsHeld = rowsHeld * 2
    Loop
    ReDim Preserve mTableCells(1 To mTableCols, 1 To rowsHeld)
End Sub

' After the data changed: the order, the layout, and the numeric columns
' are read again, and a selection past the rows goes.
Private Sub TableChanged()
    mTableVersion = mTableVersion + 1
    mTableOrderCurrent = False
    mTableShownKey = vbNullString
    mColumnLayoutKey = vbNullString
    If CLng(mValue) > mTableRows Then mValue = 0
    Touch
End Sub

' The rows in the order they show: as they came in, or stably sorted by
' the sort column so rows with equal cells keep their order.
Private Sub EnsureTableOrder()
    Dim rowNo As Long
    Dim scratch() As Long

    If mTableOrderCurrent Then Exit Sub
    mTableOrderCurrent = True
    mTableOrderGen = mTableOrderGen + 1
    If mTableRows = 0 Then Exit Sub
    ReDim mTableOrder(1 To mTableRows)
    For rowNo = 1 To mTableRows
        mTableOrder(rowNo) = rowNo
    Next rowNo
    If mSortColumn = 0 Or mTableRows < 2 Then Exit Sub
    ReDim scratch(1 To mTableRows)
    MergeTableRows 1, mTableRows, scratch
End Sub

Private Sub MergeTableRows(ByVal lowAt As Long, ByVal highAt As Long, ByRef scratch() As Long)
    Dim midAt As Long
    Dim leftAt As Long
    Dim rightAt As Long
    Dim outAt As Long

    If highAt <= lowAt Then Exit Sub
    midAt = (lowAt + highAt) \ 2
    MergeTableRows lowAt, midAt, scratch
    MergeTableRows midAt + 1, highAt, scratch
    leftAt = lowAt
    rightAt = midAt + 1
    outAt = lowAt
    Do While leftAt <= midAt And rightAt <= highAt
        If CompareTableRows(mTableOrder(rightAt), mTableOrder(leftAt)) < 0 Then
            scratch(outAt) = mTableOrder(rightAt)
            rightAt = rightAt + 1
        Else
            scratch(outAt) = mTableOrder(leftAt)
            leftAt = leftAt + 1
        End If
        outAt = outAt + 1
    Loop
    Do While leftAt <= midAt
        scratch(outAt) = mTableOrder(leftAt)
        leftAt = leftAt + 1
        outAt = outAt + 1
    Loop
    Do While rightAt <= highAt
        scratch(outAt) = mTableOrder(rightAt)
        rightAt = rightAt + 1
        outAt = outAt + 1
    Loop
    For outAt = lowAt To highAt
        mTableOrder(outAt) = scratch(outAt)
    Next outAt
End Sub

' The rows the table shows: its order, less the rows the filter hides.
' Rebuilt only when the filter, the order, or the data changed.
Private Sub EnsureTableShown()
    Dim shownKey As String
    Dim displayNo As Long
    Dim sourceRow As Long

    EnsureTableOrder
    shownKey = mTableFilter & Chr$(1) & mBoundFilterSig & Chr$(1) & CStr(mTableOrderGen) & _
        Chr$(1) & CStr(mTableVersion)
    If shownKey = mTableShownKey Then Exit Sub
    mTableShownKey = shownKey
    mTableShownCount = 0
    If mTableRows = 0 Then Exit Sub
    ReDim mTableShown(1 To mTableRows)
    For displayNo = 1 To mTableRows
        sourceRow = mTableOrder(displayNo)
        If TableRowShows(sourceRow) Then
            mTableShownCount = mTableShownCount + 1
            mTableShown(mTableShownCount) = sourceRow
        End If
    Next displayNo
End Sub

' Whether a row shows under every filter at once: the typed one, a bound
' search, and each bound column filter. Filters match the cells as
' shown, on one line.
Private Function TableRowShows(ByVal sourceRow As Long) As Boolean
    Dim columnFilter As Variant
    Dim acceptedWords As Variant
    Dim cellWords As String
    Dim matched As Boolean

    If LenB(mTableFilter) > 0 Then
        If Not TableRowHolds(sourceRow, mTableFilter) Then Exit Function
    End If
    If LenB(mBoundSearch) > 0 Then
        If Not TableRowHolds(sourceRow, mBoundSearch) Then Exit Function
    End If
    If Not mBoundColumns Is Nothing Then
        For Each columnFilter In mBoundColumns
            ' A column the table does not have yet filters nothing.
            If columnFilter(0) <= mTableCols Then
                cellWords = OneLineWords(TableCellText(columnFilter(0), _
                    mTableCells(columnFilter(0), sourceRow)))
                matched = (StrComp(cellWords, columnFilter(1), vbTextCompare) = 0)
                If Not matched Then
                    For Each acceptedWords In columnFilter(2)
                        If StrComp(cellWords, acceptedWords, vbTextCompare) = 0 Then
                            matched = True
                            Exit For
                        End If
                    Next acceptedWords
                End If
                If Not matched Then Exit Function
            End If
        Next columnFilter
    End If
    TableRowShows = True
End Function

' Whether any of a row's cells, as shown on one line, holds the words.
Private Function TableRowHolds(ByVal sourceRow As Long, ByVal filterWords As String) As Boolean
    Dim colNo As Long

    For colNo = 1 To mTableCols
        If InStr(1, OneLineWords(TableCellText(colNo, mTableCells(colNo, sourceRow))), _
            filterWords, vbTextCompare) > 0 Then
            TableRowHolds = True
            Exit Function
        End If
    Next colNo
End Function

Private Sub SetTableFilter(ByVal filterText As String)
    If filterText = mTableFilter Then Exit Sub
    mTableFilter = filterText
    mTableOffset = 0
    Touch
End Sub

' A typed key as the character it types: the two quote keys, which the
' key table names since OnKey cannot pass them bare, and any other key
' as itself.
Private Function TypedKeyChar(ByVal keyText As String) As String
    Select Case keyText
        Case "{APOS}": TypedKeyChar = "'"
        Case "{QUOTE}": TypedKeyChar = """"
        Case Else: TypedKeyChar = keyText
    End Select
End Function

' Typing while the table has the keys builds its filter; Backspace
' takes a letter off.
Private Function TypeTableFilter(ByVal keyText As String) As Boolean
    keyText = TypedKeyChar(keyText)
    If keyText = "{BS}" Then
        If LenB(mTableFilter) = 0 Then Exit Function
        SetTableFilter Left$(mTableFilter, Len(mTableFilter) - 1)
    ElseIf Len(keyText) = 1 Then
        SetTableFilter mTableFilter & keyText
    Else
        Exit Function
    End If
    TypeTableFilter = True
End Function

' Where a source row sits among the rows shown; 0 when the filter hides
' it or it is no row.
Private Function TableShownAt(ByVal sourceRow As Long) As Long
    Dim displayNo As Long

    If sourceRow < 1 Then Exit Function
    EnsureTableShown
    For displayNo = 1 To mTableShownCount
        If mTableShown(displayNo) = sourceRow Then
            TableShownAt = displayNo
            Exit Function
        End If
    Next displayNo
End Function

' Ctrl+C: the selected row, or every row shown when none is selected or
' the filter hides it, under the header row, tab-separated for pasting
' into the sheet. Dates go as yyyy-mm-dd so the sheet reads them back
' as dates.
Private Sub CopyTableRows()
    Dim clipText As String
    Dim colNo As Long
    Dim displayNo As Long

    If mTableCols = 0 Then Exit Sub
    EnsureTableShown
    For colNo = 1 To mTableCols
        clipText = clipText & IIf(colNo > 1, vbTab, vbNullString) & ClipCell(mTableHeads(colNo))
    Next colNo
    If TableShownAt(CLng(mValue)) > 0 Then
        clipText = clipText & vbCrLf & ClipRow(CLng(mValue))
    Else
        For displayNo = 1 To mTableShownCount
            clipText = clipText & vbCrLf & ClipRow(mTableShown(displayNo))
        Next displayNo
    End If
    WriteClipboardText clipText
End Sub

Private Function ClipRow(ByVal sourceRow As Long) As String
    Dim colNo As Long

    For colNo = 1 To mTableCols
        If colNo > 1 Then ClipRow = ClipRow & vbTab
        ClipRow = ClipRow & ClipCell(mTableCells(colNo, sourceRow))
    Next colNo
End Function

Private Function ClipCell(ByVal cellEntry As Variant) As String
    If IsError(cellEntry) Then
        ClipCell = ErrorCellText(cellEntry)
    ElseIf IsEmpty(cellEntry) Or IsNull(cellEntry) Then
        Exit Function
    ElseIf VarType(cellEntry) = vbDate Then
        If cellEntry = Int(cellEntry) Then
            ClipCell = Format$(cellEntry, "yyyy-mm-dd")
        Else
            ClipCell = Format$(cellEntry, "yyyy-mm-dd hh:nn:ss")
        End If
    Else
        ClipCell = OneLineWords(CStr(cellEntry))
    End If
End Function

' Words on one line, as a table row, header, or copied cell holds them: a
' line break or a tab reads as a space. A break started a line the row had
' no room for, and a tab moved every later cell a column right.
Private Function OneLineWords(ByVal someWords As String) As String
    OneLineWords = Replace(Replace(Replace(Replace(someWords, vbCrLf, " "), vbCr, " "), _
        vbLf, " "), vbTab, " ")
End Function

' Orders two rows by the sort column: numbers and dates by value, before
' text, text without case, and empty cells last whichever the direction.
Private Function CompareTableRows(ByVal rowA As Long, ByVal rowB As Long) As Long
    Dim cellA As Variant
    Dim cellB As Variant
    Dim blankA As Boolean
    Dim blankB As Boolean

    cellA = mTableCells(mSortColumn, rowA)
    cellB = mTableCells(mSortColumn, rowB)
    blankA = IsBlankCell(cellA)
    blankB = IsBlankCell(cellB)
    If blankA Or blankB Then
        If blankA And Not blankB Then CompareTableRows = 1
        If blankB And Not blankA Then CompareTableRows = -1
        Exit Function
    End If
    If IsNumberCell(cellA) And IsNumberCell(cellB) Then
        If CDbl(cellA) < CDbl(cellB) Then
            CompareTableRows = -1
        ElseIf CDbl(cellA) > CDbl(cellB) Then
            CompareTableRows = 1
        End If
    ElseIf IsNumberCell(cellA) Then
        CompareTableRows = -1
    ElseIf IsNumberCell(cellB) Then
        CompareTableRows = 1
    Else
        CompareTableRows = StrComp(TableCellText(0, cellA), TableCellText(0, cellB), _
            vbTextCompare)
    End If
    If mSortDescending Then CompareTableRows = -CompareTableRows
End Function

Private Function IsBlankCell(ByVal cellEntry As Variant) As Boolean
    If IsEmpty(cellEntry) Or IsNull(cellEntry) Then
        IsBlankCell = True
    ElseIf VarType(cellEntry) = vbString Then
        IsBlankCell = (LenB(cellEntry) = 0)
    End If
End Function

Private Function IsNumberCell(ByVal cellEntry As Variant) As Boolean
    Select Case VarType(cellEntry)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, _
            vbDate, vbByte, vbLongLong
            IsNumberCell = True
    End Select
End Function

' A cell as the table shows it: through its column's Format$ pattern
' when it has one (column 0 for none), and Excel's own words for an
' error value.
Private Function TableCellText(ByVal colNo As Long, ByVal cellEntry As Variant) As String
    If IsError(cellEntry) Then
        TableCellText = ErrorCellText(cellEntry)
    ElseIf IsEmpty(cellEntry) Or IsNull(cellEntry) Then
        Exit Function
    ElseIf colNo >= 1 And colNo <= mTableCols Then
        If LenB(mColumnFormats(colNo)) > 0 Then
            TableCellText = Format$(cellEntry, mColumnFormats(colNo))
        Else
            TableCellText = CStr(cellEntry)
        End If
    Else
        TableCellText = CStr(cellEntry)
    End If
End Function

Private Function ErrorCellText(ByVal cellEntry As Variant) As String
    If cellEntry = CVErr(xlErrNA) Then
        ErrorCellText = "#N/A"
    ElseIf cellEntry = CVErr(xlErrDiv0) Then
        ErrorCellText = "#DIV/0!"
    ElseIf cellEntry = CVErr(xlErrValue) Then
        ErrorCellText = "#VALUE!"
    ElseIf cellEntry = CVErr(xlErrRef) Then
        ErrorCellText = "#REF!"
    ElseIf cellEntry = CVErr(xlErrName) Then
        ErrorCellText = "#NAME?"
    ElseIf cellEntry = CVErr(xlErrNum) Then
        ErrorCellText = "#NUM!"
    ElseIf cellEntry = CVErr(xlErrNull) Then
        ErrorCellText = "#NULL!"
    Else
        ErrorCellText = "#ERROR"
    End If
End Function

' Column edges: asked widths first, then the width left over shared by
' the other columns in proportion to their longest text among the
' header and the first 200 rows. A column holds numbers when every
' filled cell is a number or a date; its cells and header align right.
Private Sub LayoutTableColumns(ByVal textSize As Double)
    Dim layoutKey As String
    Dim colNo As Long
    Dim rowNo As Long
    Dim weights() As Double
    Dim weightSum As Double
    Dim fixedSum As Double
    Dim spareWidth As Double
    Dim edgeAt As Double
    Dim longest As Long
    Dim cellEntry As Variant

    layoutKey = CStr(mTableVersion) & ":" & CStr(mWidth) & ":" & CStr(textSize)
    For colNo = 1 To mTableCols
        layoutKey = layoutKey & ":" & CStr(mColumnPoints(colNo)) & "/" & mColumnFormats(colNo)
    Next colNo
    If layoutKey = mColumnLayoutKey Then Exit Sub
    mColumnLayoutKey = layoutKey
    If mTableCols = 0 Then Exit Sub
    ReDim mColumnEdges(1 To mTableCols)
    ReDim mColumnNumeric(1 To mTableCols)
    ReDim weights(1 To mTableCols)
    For colNo = 1 To mTableCols
        mColumnNumeric(colNo) = (mTableRows > 0)
        For rowNo = 1 To mTableRows
            cellEntry = mTableCells(colNo, rowNo)
            If Not IsBlankCell(cellEntry) And Not IsNumberCell(cellEntry) Then
                mColumnNumeric(colNo) = False
                Exit For
            End If
        Next rowNo
        If mColumnPoints(colNo) > 0 Then
            fixedSum = fixedSum + mColumnPoints(colNo)
        Else
            longest = Len(mTableHeads(colNo)) + 2
            For rowNo = 1 To mTableRows
                If rowNo > 200 Then Exit For
                If Len(TableCellText(colNo, mTableCells(colNo, rowNo))) > longest Then
                    longest = Len(TableCellText(colNo, mTableCells(colNo, rowNo)))
                End If
            Next rowNo
            If longest < 4 Then longest = 4
            If longest > 40 Then longest = 40
            weights(colNo) = longest
            weightSum = weightSum + longest
        End If
    Next colNo
    spareWidth = mWidth - 2 - fixedSum
    If spareWidth < 0 Then spareWidth = 0
    For colNo = 1 To mTableCols
        If mColumnPoints(colNo) > 0 Then
            edgeAt = edgeAt + mColumnPoints(colNo)
        ElseIf weightSum > 0 Then
            edgeAt = edgeAt + spareWidth * weights(colNo) / weightSum
        End If
        mColumnEdges(colNo) = edgeAt
    Next colNo
End Sub

Private Function ColumnLeftEdge(ByVal colNo As Long) As Double
    If colNo > 1 Then ColumnLeftEdge = mColumnEdges(colNo - 1)
End Function

' A cell's text cut to its column, as measured in the theme's font, with
' an ellipsis when it would run into the next: past the next column's
' tab stop, a row's later cells would each land a column to the right.
' A sorted header keeps its arrow and gives up words instead.
Private Function FitCellText( _
    ByVal cellWords As String, _
    ByVal cellSpan As Double, _
    ByVal textSize As Double, _
    ByVal fontFace As String, _
    ByVal wordsBold As Boolean, _
    Optional ByVal keptTail As String _
) As String
    FitCellText = FitWordsToWidth(cellWords, cellSpan - 2 * TABLE_CELL_PAD - _
        WordsWidth(keptTail, fontFace, textSize, wordsBold), fontFace, textSize, wordsBold) & _
        keptTail
End Function

' A table: header cells over its columns, a sort arrow on the sorted
' one; rows windowed to its height, each one shape whose tab stops place
' the columns; and a footer that pages when the rows need more room.
' The selected row fills with the accent. Parts are rewritten only when
' their own look changed.
Private Sub ApplyTable(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim textSize As Double
    Dim rowPitch As Double
    Dim slotTotal As Long
    Dim colNo As Long
    Dim slotNo As Long
    Dim displayNo As Long
    Dim sourceRow As Long
    Dim headWords As String
    Dim sortMark As String
    Dim rowWords As String
    Dim layoutKey As String
    Dim rowFill As Long
    Dim rowInk As Long
    Dim headFill As Long
    Dim headInk As Long

    textSize = mFontSize
    If textSize <= 0 Then textSize = themeValue.BaseFontSize
    rowPitch = textSize + 11
    EnsureTableShown
    LayoutTableColumns textSize
    slotTotal = Int((mHeight - 2 - rowPitch) / rowPitch)
    If slotTotal < 1 Then slotTotal = 1
    ' The footer shows while rows page or a filter holds.
    mTableFooterOn = (mTableShownCount > slotTotal) Or LenB(mTableFilter) > 0 _
        Or LenB(mBoundFilterSig) > 0
    If mTableFooterOn Then
        slotTotal = Int((mHeight - 2 - 2 * rowPitch) / rowPitch)
        If slotTotal < 1 Then slotTotal = 1
    End If
    If mTableOffset > mTableShownCount - slotTotal Then
        mTableOffset = mTableShownCount - slotTotal
    End If
    If mTableOffset < 0 Then mTableOffset = 0
    mTableRowPitch = rowPitch
    mTableSlots = slotTotal
    headInk = ResolveDrawnInk(themeValue)
    If mTableCols > 0 Then EnsureRowStates mAppliedTableHeadStates, mTableCols
    For colNo = 1 To mTableCols
        sortMark = vbNullString
        If colNo = mSortColumn Then sortMark = " " & IIf(mSortDescending, ChrW(9660), ChrW(9650))
        headWords = FitCellText(OneLineWords(mTableHeads(colNo)), _
            mColumnEdges(colNo) - ColumnLeftEdge(colNo), _
            textSize, themeValue.FontName, True, sortMark)
        headFill = PointerTint(themeValue.MutedColor, themeValue.OnSurfaceColor, _
            "th" & colNo)
        SyncTableCell hostSheet, themeValue, mAppliedTableHeadStates(colNo), "th" & colNo, _
            mLeft + 1 + ColumnLeftEdge(colNo), mTop + 1, _
            mColumnEdges(colNo) - ColumnLeftEdge(colNo), rowPitch, headWords, _
            mColumnNumeric(colNo), headFill, headInk, True, textSize
    Next colNo
    ' A dropped header or row forgets its drawn state, as a drop list's
    ' rows do, so it draws whole, in place, when a wider table or a
    ' taller one brings it back.
    EnsureRowStates mAppliedTableHeadStates, mAppliedTableColsDrawn
    For colNo = mTableCols + 1 To mAppliedTableColsDrawn
        mAppliedTableHeadStates(colNo) = vbNullString
        DropPart hostSheet, "th" & colNo
    Next colNo
    mAppliedTableColsDrawn = mTableCols
    layoutKey = mColumnLayoutKey & ":" & CStr(mLeft) & ":" & CStr(mTop)
    EnsureRowStates mAppliedTableRowStates, slotTotal
    For slotNo = 1 To slotTotal
        displayNo = mTableOffset + slotNo
        If displayNo <= mTableShownCount Then
            sourceRow = mTableShown(displayNo)
            rowWords = TableRowWords(sourceRow, textSize, themeValue.FontName)
            If sourceRow = CLng(mValue) Then
                rowFill = themeValue.PrimaryColor
                rowInk = themeValue.OnPrimaryColor
            Else
                rowFill = PointerTint(themeValue.SurfaceColor, themeValue.OnSurfaceColor, _
                    "tr" & slotNo)
                If rowFill = themeValue.SurfaceColor Then rowFill = -1
                rowInk = ResolveDrawnInk(themeValue)
            End If
        ElseIf displayNo = 1 Then
            If mTableRows > 0 Then
                rowWords = Phrase(UI_NO_ROWS_MATCH)
            ElseIf LenB(mTableEmptyText) > 0 Then
                rowWords = mTableEmptyText
            Else
                rowWords = Phrase(UI_NO_ROWS)
            End If
            ' The note is cut to the table, as a cell is to its column.
            rowWords = vbTab & FitWordsToWidth(OneLineWords(rowWords), _
                mWidth - 2 - 2 * TABLE_CELL_PAD, themeValue.FontName, textSize, False)
            rowFill = -1
            rowInk = themeValue.OnMutedColor
        Else
            rowWords = vbNullString
        End If
        SyncTableRow hostSheet, themeValue, slotNo, layoutKey, rowWords, rowFill, _
            rowInk, rowPitch, textSize, (displayNo = 1 And mTableShownCount = 0)
    Next slotNo
    EnsureRowStates mAppliedTableRowStates, mAppliedTableSlotsDrawn
    For slotNo = slotTotal + 1 To mAppliedTableSlotsDrawn
        mAppliedTableRowStates(slotNo) = vbNullString
        DropPart hostSheet, "tr" & slotNo
    Next slotNo
    mAppliedTableSlotsDrawn = slotTotal
    SyncTableFooter hostSheet, themeValue, rowPitch, textSize
End Sub

' One row's cells joined for its shape: each cell after a tab, cut to
' its column, so the row's tab stops place them.
Private Function TableRowWords( _
    ByVal sourceRow As Long, _
    ByVal textSize As Double, _
    ByVal fontFace As String _
) As String
    Dim colNo As Long
    Dim fitKey As String
    Dim rowHeld As Boolean

    ' The layout key moves with the data, the widths, the size, and the
    ' formats, so a row's cut cells hold until one of them or the font
    ' changes.
    fitKey = mColumnLayoutKey & Chr$(1) & fontFace
    If fitKey <> mFittedRowsKey Or mFittedRows Is Nothing Then
        Set mFittedRows = New Collection
        mFittedRowsKey = fitKey
    End If
    On Error Resume Next
    TableRowWords = mFittedRows.Item(CStr(sourceRow))
    rowHeld = (Err.Number = 0)
    On Error GoTo 0
    If rowHeld Then Exit Function
    For colNo = 1 To mTableCols
        TableRowWords = TableRowWords & vbTab & FitCellText( _
            OneLineWords(TableCellText(colNo, mTableCells(colNo, sourceRow))), _
            mColumnEdges(colNo) - ColumnLeftEdge(colNo), textSize, fontFace, False)
    Next colNo
    mFittedRows.Add TableRowWords, CStr(sourceRow)
End Function

' A header cell: its own shape so a click knows the column.
Private Sub SyncTableCell( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByRef appliedKey As String, _
    ByVal partName As String, _
    ByVal partLeft As Double, _
    ByVal partTop As Double, _
    ByVal partWidth As Double, _
    ByVal partHeight As Double, _
    ByVal partWords As String, _
    ByVal alignRight As Boolean, _
    ByVal fillRgb As Long, _
    ByVal inkRgb As Long, _
    ByVal wordsBold As Boolean, _
    ByVal textSize As Double _
)
    Dim partKey As String
    Dim partShape As Shape

    partKey = PartsState(themeValue) & ":" & CStr(partLeft) & ":" & CStr(partWidth) & _
        ":" & CStr(partHeight) & ":" & partWords & ":" & CStr(alignRight) & ":" & _
        CStr(fillRgb) & ":" & CStr(inkRgb) & ":" & CStr(textSize)
    If appliedKey = partKey Then Exit Sub
    appliedKey = partKey
    Set partShape = EnsurePartShape(hostSheet, partName, msoShapeRectangle)
    PlacePart partShape, partLeft, partTop, partWidth, partHeight
    PaintPart partShape, fillRgb
    StyleTextPart partShape, partWords, IIf(alignRight, msoAlignRight, msoAlignLeft), _
        textSize, wordsBold, inkRgb, themeValue, leftInset:=TABLE_CELL_PAD, _
        rightInset:=TABLE_CELL_PAD
    ShowPart partShape, BoolToMso(mVisible)
End Sub

' A row slot: one shape across the table with a thin rule; its tab stops
' change only when the columns do. A slot whose place, size, and font held
' rewrites only the words, fill, and ink that changed. An empty words
' string removes it.
Private Sub SyncTableRow( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal slotNo As Long, _
    ByVal layoutKey As String, _
    ByVal rowWords As String, _
    ByVal fillRgb As Long, _
    ByVal inkRgb As Long, _
    ByVal rowPitch As Double, _
    ByVal textSize As Double, _
    ByVal emptyNote As Boolean _
)
    Dim stopsKey As String
    Dim frameKey As String
    Dim lookKey As String
    Dim priorParts() As String
    Dim priorLook() As String
    Dim partMade As Boolean
    Dim rowShape As Shape
    Dim colNo As Long

    If LenB(rowWords) = 0 Then
        If LenB(mAppliedTableRowStates(slotNo)) > 0 Then
            mAppliedTableRowStates(slotNo) = vbNullString
            DropPart hostSheet, "tr" & slotNo
        End If
        Exit Sub
    End If
    ' The tab stops follow the columns, or the empty note's one stop, so
    ' the note is in their key: a row that held it kept its lone stop when
    ' the rows came back and no column had moved.
    stopsKey = layoutKey & Chr$(4) & CStr(emptyNote)
    frameKey = stopsKey & Chr$(1) & PartsState(themeValue) & ":" & CStr(rowPitch) & _
        ":" & CStr(textSize)
    lookKey = rowWords & Chr$(2) & CStr(fillRgb) & Chr$(2) & CStr(inkRgb)
    If mAppliedTableRowStates(slotNo) = frameKey & Chr$(3) & lookKey Then Exit Sub
    priorParts = Split(mAppliedTableRowStates(slotNo) & Chr$(3), Chr$(3))
    mAppliedTableRowStates(slotNo) = frameKey & Chr$(3) & lookKey
    ' A row made anew, as after a hand deleted it, draws in full; its old
    ' state only said what the lost shape had.
    Set rowShape = EnsurePartShape(hostSheet, "tr" & slotNo, msoShapeRectangle, partMade)
    If priorParts(0) = frameKey And Not partMade Then
        priorLook = Split(priorParts(1) & Chr$(2) & Chr$(2), Chr$(2))
        If priorLook(1) <> CStr(fillRgb) Then
            rowShape.Fill.Visible = BoolToMso(fillRgb >= 0)
            If fillRgb >= 0 Then rowShape.Fill.ForeColor.RGB = fillRgb
        End If
        With rowShape.TextFrame2.TextRange
            If priorLook(0) <> rowWords Then .Text = rowWords
            If priorLook(2) <> CStr(inkRgb) Or priorLook(0) <> rowWords Then
                .Font.Fill.ForeColor.RGB = inkRgb
            End If
        End With
        Exit Sub
    End If
    PlacePart rowShape, mLeft + 1, mTop + 1 + slotNo * rowPitch, mWidth - 2, rowPitch
    PaintPart rowShape, fillRgb, themeValue.BorderColor, 0.5
    StyleTextPart rowShape, rowWords, msoAlignLeft, textSize, False, inkRgb, themeValue
    If Split(priorParts(0) & Chr$(1), Chr$(1))(0) <> stopsKey Or partMade Then
        ClearTabStops rowShape
        With rowShape.TextFrame2.TextRange.ParagraphFormat.TabStops
            If emptyNote Then
                .Add msoTabStopLeft, TABLE_CELL_PAD
            Else
                For colNo = 1 To mTableCols
                    If mColumnNumeric(colNo) Then
                        .Add msoTabStopRight, mColumnEdges(colNo) - TABLE_CELL_PAD
                    Else
                        .Add msoTabStopLeft, ColumnLeftEdge(colNo) + TABLE_CELL_PAD
                    End If
                Next colNo
            End If
        End With
    End If
    ShowPart rowShape, BoolToMso(mVisible)
End Sub

Private Sub ClearTabStops(ByVal wordsShape As Shape)
    With wordsShape.TextFrame2.TextRange.ParagraphFormat.TabStops
        Do While .Count > 0
            .Item(1).Clear
        Loop
    End With
End Sub

' The footer while the rows outgrow the table: which rows show of how
' many, and arrows that page, muted at the ends. The words and each arrow
' keep their own key, so the pointer moving over an arrow repaints that
' arrow's fill and nothing else.
Private Sub SyncTableFooter( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal rowPitch As Double, _
    ByVal textSize As Double _
)
    Dim footKey As String
    Dim footTop As Double
    Dim lastShown As Long
    Dim labelShape As Shape
    Dim footWords As String

    If Not mTableFooterOn Then
        If LenB(mAppliedTableFootSig) = 0 Then Exit Sub
        mAppliedTableFootSig = vbNullString
        mAppliedPagerUpSig = vbNullString
        mAppliedPagerDownSig = vbNullString
        DropPart hostSheet, "tf"
        DropPart hostSheet, "tp"
        DropPart hostSheet, "tn"
        Exit Sub
    End If
    lastShown = mTableOffset + mTableSlots
    If lastShown > mTableShownCount Then lastShown = mTableShownCount
    ' Cut to the room left of the arrows, which a long filter overran.
    footWords = FitWordsToWidth(OneLineWords(FooterWords(lastShown)), _
        mWidth - 2 - 2 * PAGER_TARGET - 8 - TABLE_CELL_PAD - 2, themeValue.FontName, _
        textSize - 1, False)
    footTop = mTop + mHeight - 1 - rowPitch
    footKey = PartsState(themeValue) & Chr$(1) & footWords
    If footKey <> mAppliedTableFootSig Then
        mAppliedTableFootSig = footKey
        Set labelShape = EnsurePartShape(hostSheet, "tf", msoShapeRectangle)
        PlacePart labelShape, mLeft + 1, footTop, mWidth - 2 - 2 * PAGER_TARGET - 8, rowPitch
        PaintPart labelShape, -1
        StyleTextPart labelShape, footWords, msoAlignLeft, textSize - 1, False, _
            themeValue.OnMutedColor, themeValue, leftInset:=TABLE_CELL_PAD
        ShowPart labelShape, BoolToMso(mVisible)
    End If
    SyncTablePager hostSheet, themeValue, "tp", ChrW(9664), _
        mLeft + mWidth - 2 * PAGER_TARGET - 6, footTop + (rowPitch - PAGER_TARGET) / 2, _
        mTableOffset > 0, textSize, mAppliedPagerUpSig
    SyncTablePager hostSheet, themeValue, "tn", ChrW(9654), _
        mLeft + mWidth - PAGER_TARGET - 4, footTop + (rowPitch - PAGER_TARGET) / 2, _
        lastShown < mTableShownCount, textSize, mAppliedPagerDownSig
End Sub

' "1-6 of 14", and with a filter "Filter "ap": 1-3 of 3"; no rows
' shown reads "0 of 0".
Private Function FooterWords(ByVal lastShown As Long) As String
    If mTableShownCount = 0 Then
        FooterWords = Phrase(UI_ROW_RANGE_EMPTY)
    Else
        FooterWords = Phrase(UI_ROW_RANGE, mTableOffset + 1, lastShown, mTableShownCount)
    End If
    If LenB(mTableFilter) > 0 Then
        FooterWords = Phrase(UI_FILTER_NOTE, mTableFilter, FooterWords)
    End If
End Function

' A table's paging arrow; one drawn in this place and state before, and
' still there, takes only the pointer's tint.
Private Sub SyncTablePager( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal partName As String, _
    ByVal glyph As String, _
    ByVal partLeft As Double, _
    ByVal partTop As Double, _
    ByVal pagerOn As Boolean, _
    ByVal textSize As Double, _
    ByRef appliedKey As String _
)
    Dim pagerShape As Shape
    Dim pagerFill As Long
    Dim frameKey As String
    Dim pagerKey As String
    Dim priorFrame As String
    Dim partMade As Boolean

    pagerFill = themeValue.SurfaceColor
    If pagerOn Then
        pagerFill = PointerTint(themeValue.SurfaceColor, themeValue.OnSurfaceColor, partName)
    End If
    frameKey = PartsState(themeValue) & ":" & CStr(partLeft) & ":" & CStr(partTop) & ":" & _
        CStr(pagerOn)
    pagerKey = frameKey & Chr$(3) & CStr(pagerFill)
    If pagerKey = appliedKey Then Exit Sub
    priorFrame = Split(appliedKey & Chr$(3), Chr$(3))(0)
    appliedKey = pagerKey
    Set pagerShape = EnsurePartShape(hostSheet, partName, msoShapeRoundedRectangle, partMade)
    If priorFrame = frameKey And Not partMade Then
        PaintPart pagerShape, pagerFill
        Exit Sub
    End If
    PlacePart pagerShape, partLeft, partTop, PAGER_TARGET, PAGER_TARGET
    PaintPart pagerShape, pagerFill
    StyleTextPart pagerShape, glyph, msoAlignCenter, textSize - 2, False, _
        IIf(pagerOn And mEnabled, themeValue.OnSurfaceColor, themeValue.BorderColor), themeValue
    ShowPart pagerShape, BoolToMso(mVisible)
End Sub

' The table part under a point, from the last layout: a header cell, a
' row slot, or a footer arrow.
Private Function TablePartAt(ByVal pointsX As Double, ByVal pointsY As Double) As String
    Dim colNo As Long
    Dim slotNo As Long

    If mTableRowPitch <= 0 Or mTableCols = 0 Then Exit Function
    If pointsY < mTop + 1 + mTableRowPitch Then
        For colNo = 1 To mTableCols
            If pointsX - mLeft - 1 < mColumnEdges(colNo) Then
                TablePartAt = "th" & colNo
                Exit Function
            End If
        Next colNo
        Exit Function
    End If
    If mTableFooterOn And pointsY >= mTop + mHeight - 1 - mTableRowPitch Then
        If pointsX >= mLeft + mWidth - PAGER_TARGET - 4 Then
            TablePartAt = "tn"
        ElseIf pointsX >= mLeft + mWidth - 2 * PAGER_TARGET - 6 Then
            TablePartAt = "tp"
        End If
        Exit Function
    End If
    slotNo = Int((pointsY - mTop - 1) / mTableRowPitch)
    If slotNo >= 1 And slotNo <= mTableSlots _
        And mTableOffset + slotNo <= mTableShownCount Then
        TablePartAt = "tr" & slotNo
    End If
End Function

' A header click sorts by its column, ascending first and then flipping;
' a row click selects its row; the footer arrows page. True when the
' selection changed, so the handlers run.
Private Function ClickTable(ByVal hostApp As ReDimUI, ByVal partName As String) As Boolean
    Dim partNumber As Long
    Dim sourceRow As Long

    If Len(partName) > 2 And IsNumeric(Mid$(partName, 3)) Then
        partNumber = CLng(Mid$(partName, 3))
    End If
    Select Case Left$(partName, 2)
        Case "th"
            If partNumber < 1 Or partNumber > mTableCols Then Exit Function
            If mSortColumn = partNumber Then
                mSortDescending = Not mSortDescending
            Else
                mSortColumn = partNumber
                mSortDescending = False
            End If
            mTableOrderCurrent = False
            mTableOffset = 0
            Touch
        Case "tr"
            EnsureTableShown
            If partNumber < 1 Or mTableOffset + partNumber > mTableShownCount Then Exit Function
            sourceRow = mTableShown(mTableOffset + partNumber)
            ClickTable = SelectTableRow(hostApp, sourceRow)
            ' The second click of a double click on the row opens it.
            If RowDoubleClicked("row" & sourceRow) Then RunRowOpen hostApp
        Case Else
            If partName = "tp" Then
                PageTable -1
            ElseIf partName = "tn" Then
                PageTable 1
            End If
    End Select
End Function

Private Sub PageTable(ByVal pageDirection As Long)
    Dim offsetBefore As Long

    offsetBefore = mTableOffset
    mTableOffset = mTableOffset + pageDirection * mTableSlots
    If mTableOffset > mTableShownCount - mTableSlots Then
        mTableOffset = mTableShownCount - mTableSlots
    End If
    If mTableOffset < 0 Then mTableOffset = 0
    If mTableOffset <> offsetBefore Then Touch
End Sub

' Selects a row by its source number: the first cell writes to WritesTo.
' Re-selecting the selected row changes nothing.
Private Function SelectTableRow(ByVal hostApp As ReDimUI, ByVal sourceRow As Long) As Boolean
    If sourceRow < 1 Or sourceRow > mTableRows Then Exit Function
    If sourceRow = CLng(mValue) Then Exit Function
    mValue = sourceRow
    If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, mTableCells(1, sourceRow)
    Touch
    SelectTableRow = True
End Function

' Up and Down move the selection a row among the rows shown, Page Up and
' Page Down a page, Home and End to the first and last; the rows scroll
' to keep it in view, and each move fires OnChange. Typing filters the
' rows, Ctrl+C copies, and Enter opens the selected row when the table
' has OnRowOpen.
Private Sub HandleTableKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim shownAt As Long
    Dim aimAt As Long
    Dim stepDirection As Long

    Select Case keyText
        Case "{ENTER}"
            If LenB(mRowOpenProc) > 0 And TableShownAt(CLng(mValue)) > 0 Then
                RunRowOpen hostApp
            Else
                hostApp.ClickDefaultButton
            End If
            Exit Sub
        Case "{COPY}"
            CopyTableRows
            Exit Sub
    End Select
    If TypeTableFilter(keyText) Then Exit Sub
    EnsureTableShown
    If mTableShownCount = 0 Then Exit Sub
    ' With no row selected, Up lands on the first.
    shownAt = TableShownAt(CLng(mValue))
    If Not MoveKeyAim(keyText, shownAt, 1, mTableShownCount, mTableSlots, aimAt, stepDirection) Then Exit Sub
    If aimAt < 1 Then aimAt = 1
    If aimAt > mTableShownCount Then aimAt = mTableShownCount
    If aimAt <= mTableOffset Then mTableOffset = aimAt - 1
    If aimAt > mTableOffset + mTableSlots Then mTableOffset = aimAt - mTableSlots
    If SelectTableRow(hostApp, mTableShown(aimAt)) Then
        RunClickHandlers hostApp
    Else
        Touch
    End If
End Sub

Private Sub RunRowOpen(ByVal hostApp As ReDimUI)
    If LenB(mRowOpenProc) = 0 Then Exit Sub
    ReDimUI.RunHandlerAs hostApp, Me, mRowOpenProc
End Sub

Friend Sub JoinStack(ByVal memberId As String)
    If mStackMembers Is Nothing Then Set mStackMembers = New Collection
    mStackMembers.Add memberId
    MarkStackStale
End Sub

' Drops a member from the order; "" drops only members that no longer
' exist.
Friend Sub LeaveStack(ByVal memberId As String)
    Dim idx As Long
    Dim hostApp As ReDimUI
    Dim memberValue As ReDimUI

    If mStackMembers Is Nothing Then Exit Sub
    Set hostApp = OwnerApp
    For idx = mStackMembers.Count To 1 Step -1
        If LenB(memberId) = 0 Then
            If Not hostApp.TryGetComponent(CStr(mStackMembers.Item(idx)), memberValue) Then
                mStackMembers.Remove idx
            End If
        ElseIf StrComp(CStr(mStackMembers.Item(idx)), memberId, vbTextCompare) = 0 Then
            mStackMembers.Remove idx
        End If
    Next idx
    MarkStackStale
End Sub

Friend Sub MarkStackStale()
    mStackGen = mStackGen + 1
End Sub

' The room a control takes in its stack's flow: nothing while hidden;
' otherwise its size, with the caption row above it and the note row
' under a field that keeps one. A stack measures its members.
Friend Sub MeasureFlow( _
    ByVal themeValue As ReDimUI, _
    ByRef flowShown As Boolean, _
    ByRef flowWidth As Double, _
    ByRef flowHeight As Double, _
    ByRef rowAbove As Double, _
    ByRef rowBelow As Double _
)
    flowShown = mVisible
    If Not flowShown Then Exit Sub
    If mKind = KIND_STACK Then
        LayOutStack themeValue, 0, 0, False, flowWidth, flowHeight
    Else
        ' A Toggle's caption room is known once drawn, and the change
        ' queues the stack's reflow (NoteFlow).
        flowWidth = DrawnSpan()
        flowHeight = mHeight
    End If
    rowAbove = CaptionRoom(themeValue)
    rowBelow = NoteRoom(themeValue)
End Sub

' The caption's row: a point smaller than the control's text, and its gap.
Private Function CaptionRoom(ByVal themeValue As ReDimUI) As Double
    If LenB(mCaptionText) = 0 Then Exit Function
    CaptionRoom = mFontSize
    If CaptionRoom <= 0 Then CaptionRoom = themeValue.BaseFontSize
    CaptionRoom = CaptionRoom + 7
End Function

' The note row under a field that keeps one: a hint, or a check, rule,
' or cap whose message or count shows there. Reserving it for the rule
' rather than the message keeps the stack still while a message comes
' and goes.
Private Function NoteRoom(ByVal themeValue As ReDimUI) As Double
    If LenB(mHintText) = 0 Then
        ' A required pick shows its message in the same row.
        If IsPickKind() And (mRequired Or LenB(mErrorText) > 0) Then GoTo Reserve
        If Not IsFloatField() Then Exit Function
        If LenB(mValidateProc) = 0 And Not mRequired And LenB(mErrorText) = 0 _
            And mMaxLength = 0 Then Exit Function
    End If
Reserve:
    NoteRoom = mFontSize
    If NoteRoom <= 0 Then NoteRoom = themeValue.BaseFontSize
    NoteRoom = NoteRoom + 5
End Function

' Lays the members out from an origin: down, each shown member at the
' padding's left edge below the one before, or across, their tops below
' the tallest caption. With fillSlots the slots are kept for the
' members; the content's extent comes back either way, measured from
' the members' sizes alone, so a stack inside another measures without
' a place.
Private Sub LayOutStack( _
    ByVal themeValue As ReDimUI, _
    ByVal originLeft As Double, _
    ByVal originTop As Double, _
    ByVal fillSlots As Boolean, _
    ByRef contentWidth As Double, _
    ByRef contentHeight As Double _
)
    Dim hostApp As ReDimUI
    Dim memberValue As ReDimUI
    Dim memberId As Variant
    Dim flowShown As Boolean
    Dim flowWidth As Double
    Dim flowHeight As Double
    Dim rowAbove As Double
    Dim rowBelow As Double
    Dim maxAbove As Double
    Dim rowReach As Double
    Dim cursorAt As Double
    Dim innerWidth As Double
    Dim shownCount As Long

    contentWidth = 0
    contentHeight = 0
    If fillSlots Then mStackSlotCount = 0
    If mStackMembers Is Nothing Then
        contentWidth = 2 * mStackPadding
        contentHeight = 2 * mStackPadding
        Exit Sub
    End If
    Set hostApp = OwnerApp
    If fillSlots Then
        ReDim mStackSlotIds(1 To mStackMembers.Count + 1)
        ReDim mStackSlotLefts(1 To mStackMembers.Count + 1)
        ReDim mStackSlotTops(1 To mStackMembers.Count + 1)
        ReDim mStackSlotSpans(1 To mStackMembers.Count + 1)
    End If
    If mStackAcross Then
        For Each memberId In mStackMembers
            If hostApp.TryGetComponent(CStr(memberId), memberValue) Then
                memberValue.MeasureFlow themeValue, flowShown, flowWidth, flowHeight, _
                    rowAbove, rowBelow
                If flowShown And rowAbove > maxAbove Then maxAbove = rowAbove
            End If
        Next memberId
        cursorAt = originLeft + mStackPadding
    Else
        cursorAt = originTop + mStackPadding
        innerWidth = mWidth - 2 * mStackPadding
    End If
    For Each memberId In mStackMembers
        If hostApp.TryGetComponent(CStr(memberId), memberValue) Then
            memberValue.MeasureFlow themeValue, flowShown, flowWidth, flowHeight, _
                rowAbove, rowBelow
            If flowShown Then
                shownCount = shownCount + 1
                If mStackAcross Then
                    If fillSlots Then
                        mStackSlotIds(shownCount) = CStr(memberId)
                        mStackSlotLefts(shownCount) = cursorAt
                        mStackSlotTops(shownCount) = originTop + mStackPadding + maxAbove
                    End If
                    cursorAt = cursorAt + flowWidth + mStackGap
                    If flowHeight + rowBelow > rowReach Then rowReach = flowHeight + rowBelow
                Else
                    ' Stretch widens controls; a stack inside keeps its own
                    ' width, which its content sets across, and a switch
                    ' its own, where it ran the full width with its caption
                    ' hanging past the stack.
                    If mStackStretch And innerWidth > 0 And Not mStackAutoWidth _
                        And memberValue.ComponentKind <> KIND_STACK _
                        And memberValue.ComponentKind <> KIND_TOGGLE Then
                        flowWidth = innerWidth
                        If fillSlots Then mStackSlotSpans(shownCount) = innerWidth
                    End If
                    If fillSlots Then
                        mStackSlotIds(shownCount) = CStr(memberId)
                        mStackSlotLefts(shownCount) = originLeft + mStackPadding
                        mStackSlotTops(shownCount) = cursorAt + rowAbove
                    End If
                    cursorAt = cursorAt + rowAbove + flowHeight + rowBelow + mStackGap
                    If flowWidth > rowReach Then rowReach = flowWidth
                End If
            End If
        End If
    Next memberId
    If fillSlots Then mStackSlotCount = shownCount
    If mStackAcross Then
        contentWidth = cursorAt - originLeft + mStackPadding
        If shownCount > 0 Then contentWidth = contentWidth - mStackGap
        contentHeight = maxAbove + rowReach + 2 * mStackPadding
    Else
        contentHeight = cursorAt - originTop + mStackPadding
        If shownCount > 0 Then contentHeight = contentHeight - mStackGap
        contentWidth = rowReach + 2 * mStackPadding
        If Not mStackAutoWidth And mWidth > 0 Then contentWidth = mWidth
    End If
End Sub

' Lays the stack out at its place when a member, the stack, or its
' place changed since the last layout, and sizes the stack to the
' content: its height, and its width across or when given 0.
Private Sub ArrangeStack()
    Dim contentWidth As Double
    Dim contentHeight As Double

    If mStackLaidGen = mStackGen And mStackLaidLeft = mLeft And mStackLaidTop = mTop _
        And mStackLaidWidth = mWidth Then
        ' A stack placed At a range read the range's height again; the
        ' layout's stands, where the panel shrank to the range.
        mHeight = mStackLaidHeight
        Exit Sub
    End If
    LayOutStack OwnerApp.Theme, mLeft, mTop, True, contentWidth, contentHeight
    If contentHeight < 1 Then contentHeight = 1
    mHeight = contentHeight
    mStackLaidHeight = contentHeight
    If mStackAcross Or mStackAutoWidth Then
        If contentWidth < 1 Then contentWidth = 1
        mWidth = contentWidth
    End If
    mStackLaidGen = mStackGen
    mStackLaidLeft = mLeft
    mStackLaidTop = mTop
    mStackLaidWidth = mWidth
End Sub

' A member's slot from the last layout, with the width a stretching
' stack gives it (0 for its own); False while the member is hidden.
Friend Function StackSlot( _
    ByVal memberId As String, _
    ByRef slotLeft As Double, _
    ByRef slotTop As Double, _
    ByRef slotSpan As Double _
) As Boolean
    Dim slotNo As Long

    For slotNo = 1 To mStackSlotCount
        If StrComp(mStackSlotIds(slotNo), memberId, vbTextCompare) = 0 Then
            slotLeft = mStackSlotLefts(slotNo)
            slotTop = mStackSlotTops(slotNo)
            slotSpan = mStackSlotSpans(slotNo)
            StackSlot = True
            Exit Function
        End If
    Next slotNo
End Function

' Whether a member stands somewhere other than the slot given.
Friend Function SlotMoved( _
    ByVal slotLeft As Double, _
    ByVal slotTop As Double, _
    ByVal slotSpan As Double _
) As Boolean
    SlotMoved = Abs(mLeft - slotLeft) > 0.01 Or Abs(mTop - slotTop) > 0.01
    If slotSpan > 0 Then
        SlotMoved = SlotMoved Or Abs(mWidth - slotSpan) > 0.01
    Else
        ' A member left stretched by a stretch that ended takes its own
        ' width back, where one whose place held stayed wide.
        SlotMoved = SlotMoved Or mStretched
    End If
End Function

' After a stack draws: members whose slot changed apply at it, and when
' the stack showed or hid, every member applies to follow it.
Private Sub MoveStackMembers( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal hostApp As ReDimUI _
)
    Dim memberValue As ReDimUI
    Dim memberId As Variant
    Dim slotNo As Long

    If mStackMembers Is Nothing Then Exit Sub
    If mVisible <> mAppliedStackShown Then
        mAppliedStackShown = mVisible
        For Each memberId In mStackMembers
            If hostApp.TryGetComponent(CStr(memberId), memberValue) Then
                memberValue.Apply hostSheet, themeValue, hostApp
            End If
        Next memberId
        Exit Sub
    End If
    For slotNo = 1 To mStackSlotCount
        If hostApp.TryGetComponent(mStackSlotIds(slotNo), memberValue) Then
            If memberValue.SlotMoved(mStackSlotLefts(slotNo), mStackSlotTops(slotNo), _
                mStackSlotSpans(slotNo)) Then
                memberValue.Apply hostSheet, themeValue, hostApp
            End If
        End If
    Next slotNo
End Sub

' A queued reflow: the stack lays out again and draws, which moves the
' members whose place changed.
Friend Sub ReflowMembers( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal hostApp As ReDimUI _
)
    MarkStackStale
    hostApp.NextGeometryPass
    Apply hostSheet, themeValue, hostApp
End Sub

' After a member draws: when the room it takes changed, its stack
' queues a reflow for the end of the flush.
Private Sub NoteFlow(ByVal hostApp As ReDimUI, ByVal themeValue As ReDimUI)
    Dim flowShown As Boolean
    Dim flowWidth As Double
    Dim flowHeight As Double
    Dim rowAbove As Double
    Dim rowBelow As Double
    Dim flowKey As String

    MeasureFlow themeValue, flowShown, flowWidth, flowHeight, rowAbove, rowBelow
    flowKey = CStr(flowShown) & ":" & CStr(flowWidth) & ":" & CStr(flowHeight) & _
        ":" & CStr(rowAbove) & ":" & CStr(rowBelow)
    If flowKey = mAppliedFlowSig Then Exit Sub
    mAppliedFlowSig = flowKey
    hostApp.QueueReflow mStackId
End Sub

' Opens or closes an expander from a click or a key: its panel follows,
' and WritesTo takes the new state.
Private Sub ToggleExpander(ByVal hostApp As ReDimUI)
    mChecked = Not mChecked
    If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, mChecked
    Touch
End Sub

' A date without its time of day.
Private Function DayOnly(ByVal anyDate As Date) As Date
    DayOnly = DateSerial(Year(anyDate), Month(anyDate), Day(anyDate))
End Function

Private Function DayInRange(ByVal candidateDay As Date) As Boolean
    If mDateEarliest <> 0 And candidateDay < mDateEarliest Then Exit Function
    If mDateLatest <> 0 And candidateDay > mDateLatest Then Exit Function
    DayInRange = True
End Function

' The nearest day DateRange allows: the keyboard cursor stops at the
' range's ends, as a native month calendar's does.
Private Function DayClamped(ByVal candidateDay As Date) As Date
    DayClamped = candidateDay
    If mDateEarliest <> 0 And candidateDay < mDateEarliest Then DayClamped = mDateEarliest
    If mDateLatest <> 0 And candidateDay > mDateLatest Then DayClamped = mDateLatest
End Function

' Where the calendar card sits: under the face, or over it when the list
' rule found no room below.
Private Function CalendarTop() As Double
    If mListFlipped Then
        CalendarTop = mTop - CAL_DEPTH - 2
    Else
        CalendarTop = mTop + mHeight + 2
    End If
End Function

' The first day the grid shows: the start of the week that holds the
' month's first day, by the system's first day of the week.
Private Function CalendarGridStart() As Double
    CalendarGridStart = CDbl(mCalendarMonth) - (Weekday(mCalendarMonth, vbUseSystemDayOfWeek) - 1)
End Function

' Whether a grid cell's serial is a day a Date holds; the grid of January
' 100 starts before the first, and December 9999's runs past the last.
Private Function CalendarCellExists(ByVal cellSerial As Double) As Boolean
    CalendarCellExists = (cellSerial >= DAY_SERIAL_FIRST And cellSerial <= DAY_SERIAL_LAST)
End Function

Private Sub OpenCalendar()
    Dim anchorDay As Date

    mSelectOpen = True
    ' The held date or today, moved into DateRange: a month with no day
    ' the range allows had both arrows muted, stranding the mouse there.
    anchorDay = Date
    If mValue <> 0 Then anchorDay = CDate(mValue)
    anchorDay = DayClamped(anchorDay)
    mCalendarMonth = DateSerial(Year(anchorDay), Month(anchorDay), 1)
    mCalendarCursor = anchorDay
    NoteListOpened
End Sub

' A click on the face or its caret opens or closes the calendar, an
' arrow turns the month, and a day picks it. True when the date changed,
' so the handlers run.
Private Function ClickCalendar(ByVal hostApp As ReDimUI, ByVal partName As String) As Boolean
    Dim cellSerial As Double

    ' The week rows, the day marks, and the card lie over the days; the
    ' pointer says which day a click on them meant.
    If IsCalendarCover(partName) Then
        partName = CalendarPartUnderPointer()
        If LenB(partName) = 0 Then Exit Function
    End If
    Select Case partName
        Case vbNullString, "caret", "fc"
            ' The face, its caret, or its caption. A calendar a click opens
            ' takes the keys, as a filterable list does, so Esc closes it
            ' and the arrows move its day.
            If mSelectOpen Then
                mSelectOpen = False
            Else
                OpenCalendar
                TakeFocus hostApp, False
            End If
            Touch
        Case "cp", "cn"
            If Not mSelectOpen Then Exit Function
            TurnCalendarMonth IIf(partName = "cp", -1, 1)
        Case Else
            If Left$(partName, 2) <> "cd" Or Not IsNumeric(Mid$(partName, 3)) Then
                Exit Function
            End If
            If Not mSelectOpen Then Exit Function
            cellSerial = CalendarGridStart() + CLng(Mid$(partName, 3)) - 1
            If Not CalendarCellExists(cellSerial) Then Exit Function
            ClickCalendar = PickCalendarDay(hostApp, CDate(cellSerial))
    End Select
End Function

' Turns the open calendar a month back or on, from a click or a held
' arrow. The keyboard cursor keeps its day of the month, or the month's
' last day when the new month is shorter.
Private Sub TurnCalendarMonth(ByVal monthStep As Long)
    ' DateRange stops the arrows at the months that hold a day it allows.
    If Not CanTurnMonth(monthStep) Then Exit Sub
    mCalendarMonth = DateAdd("m", monthStep, mCalendarMonth)
    ' The cursor keeps its day of the month, or the month's last day.
    If Day(mCalendarCursor) > Day(MonthEndDay(mCalendarMonth)) Then
        mCalendarCursor = MonthEndDay(mCalendarMonth)
    Else
        mCalendarCursor = DateSerial(Year(mCalendarMonth), Month(mCalendarMonth), _
            Day(mCalendarCursor))
    End If
    mCalendarCursor = DayClamped(mCalendarCursor)
    Touch
End Sub

' True when the month a step away holds a day DateRange allows.
Private Function CanTurnMonth(ByVal monthStep As Long) As Boolean
    Dim firstDay As Date

    ' No month lies before January 100 or after December 9999.
    If Not MonthExists(mCalendarMonth, monthStep) Then Exit Function
    firstDay = DateAdd("m", monthStep, mCalendarMonth)
    If mDateLatest <> 0 And firstDay > mDateLatest Then Exit Function
    If mDateEarliest <> 0 And MonthEndDay(firstDay) < mDateEarliest Then Exit Function
    CanTurnMonth = True
End Function

' Whether the month a number of months on from a day's is one a Date
' holds: January 100 to December 9999, months 1200 to 119999 counted from
' the year 0. The count is a Long: Year times 12 as Integers overflows
' past the year 2730.
Private Function MonthExists(ByVal someDay As Date, ByVal monthStep As Long) As Boolean
    Dim monthIndex As Long

    monthIndex = CLng(Year(someDay)) * 12 + Month(someDay) - 1 + monthStep
    MonthExists = (monthIndex >= 1200 And monthIndex <= 119999)
End Function

' The last day of a day's month. DateSerial's day 0 of the next month
' raises for December 9999, which has no next month.
Private Function MonthEndDay(ByVal someDay As Date) As Date
    If Month(someDay) = 12 Then
        MonthEndDay = DateSerial(Year(someDay), 12, 31)
    Else
        MonthEndDay = DateSerial(Year(someDay), Month(someDay) + 1, 0)
    End If
End Function

' A day some months on, as DateAdd gives it, stopping at the first or
' last day a Date holds instead of raising past them.
Private Function MonthsOn(ByVal someDay As Date, ByVal monthStep As Long) As Date
    If MonthExists(someDay, monthStep) Then
        MonthsOn = DateAdd("m", monthStep, someDay)
    ElseIf monthStep < 0 Then
        MonthsOn = CDate(DAY_SERIAL_FIRST)
    Else
        MonthsOn = CDate(DAY_SERIAL_LAST)
    End If
End Function

' Picks a calendar day: the calendar closes, and a new date writes to
' WritesTo and returns True for OnChange. A day outside DateRange is not
' picked.
Private Function PickCalendarDay(ByVal hostApp As ReDimUI, ByVal pickedDay As Date) As Boolean
    If Not DayInRange(pickedDay) Then Exit Function
    mSelectOpen = False
    If CDbl(pickedDay) <> mValue Then
        mValue = CDbl(pickedDay)
        If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, pickedDay
        RecheckPick hostApp
        PickCalendarDay = True
    End If
    Touch
End Function

' Closed, Alt+Down, F4, Space, and Down open the calendar on the date
' held or today. Open, the arrows move a day or a week, Page Up and
' Page Down a month, Home and End to the month's first and last day,
' and Enter or Space picks the day the keys reached.
Private Sub HandleDateKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim aimSerial As Double

    If Not mSelectOpen Then
        Select Case keyText
            Case "{ALTDOWN}", "{F4}", " ", "{DOWN}"
                OpenCalendar
                Touch
            Case "{ENTER}"
                hostApp.ClickDefaultButton
        End Select
        Exit Sub
    End If
    ' A serial, not a Date: a step past the first or last day a Date
    ' holds stops there instead of raising.
    aimSerial = CDbl(mCalendarCursor)
    Select Case keyText
        Case "{LEFT}"
            aimSerial = aimSerial - 1
        Case "{RIGHT}"
            aimSerial = aimSerial + 1
        Case "{UP}"
            aimSerial = aimSerial - 7
        Case "{DOWN}"
            aimSerial = aimSerial + 7
        Case "{PGUP}"
            aimSerial = CDbl(MonthsOn(mCalendarCursor, -1))
        Case "{PGDN}"
            aimSerial = CDbl(MonthsOn(mCalendarCursor, 1))
        Case "{CTRLPGUP}"
            aimSerial = CDbl(MonthsOn(mCalendarCursor, -12))
        Case "{CTRLPGDN}"
            aimSerial = CDbl(MonthsOn(mCalendarCursor, 12))
        Case "{HOME}"
            aimSerial = CDbl(DateSerial(Year(mCalendarCursor), Month(mCalendarCursor), 1))
        Case "{END}"
            aimSerial = CDbl(MonthEndDay(mCalendarCursor))
        Case "{ENTER}", " "
            If PickCalendarDay(hostApp, mCalendarCursor) Then RunClickHandlers hostApp
            Exit Sub
        Case "{F4}", "{ALTUP}"
            CloseDropList
            Exit Sub
        Case Else
            Exit Sub
    End Select
    If aimSerial < DAY_SERIAL_FIRST Then aimSerial = DAY_SERIAL_FIRST
    If aimSerial > DAY_SERIAL_LAST Then aimSerial = DAY_SERIAL_LAST
    mCalendarCursor = DayClamped(CDate(aimSerial))
    mCalendarMonth = DateSerial(Year(mCalendarCursor), Month(mCalendarCursor), 1)
    Touch
End Sub

' The calendar part under a point: the month arrows, or a day cell.
Private Function CalendarPartAt(ByVal pointsX As Double, ByVal pointsY As Double) As String
    Dim gridX As Double
    Dim gridY As Double

    gridX = pointsX - mLeft - CAL_PAD
    gridY = pointsY - CalendarTop() - CAL_PAD
    If gridX < 0 Or gridX >= 7 * CAL_CELL_W Or gridY < 0 Then Exit Function
    If gridY < CAL_HEAD_H Then
        If gridX < CAL_CELL_W Then
            CalendarPartAt = "cp"
        ElseIf gridX >= 6 * CAL_CELL_W Then
            CalendarPartAt = "cn"
        End If
        Exit Function
    End If
    gridY = gridY - CAL_HEAD_H - CAL_WEEK_H
    If gridY < 0 Or gridY >= 6 * CAL_CELL_H Then Exit Function
    CalendarPartAt = "cd" & (Int(gridY / CAL_CELL_H) * 7 + Int(gridX / CAL_CELL_W) + 1)
End Function

' True for a calendar part that lies over the days rather than naming
' one: the card, the weekday line, a week, or a day mark.
Private Function IsCalendarCover(ByVal partName As String) As Boolean
    Select Case partName
        Case "cb", "cw", "cs", "cv", "ct", "cc", "cr1", "cr2", "cr3", "cr4", "cr5", "cr6"
            IsCalendarCover = True
    End Select
End Function

' The calendar part under the pointer: an arrow, a day, or nothing.
Private Function CalendarPartUnderPointer() As String
    Dim pointsX As Double
    Dim pointsY As Double

    If Not mSelectOpen Then Exit Function
    If Not PointerPoints(pointsX, pointsY) Then Exit Function
    CalendarPartUnderPointer = CalendarPartAt(pointsX, pointsY)
End Function

' The open calendar: a card under the face (over it when there is no room
' below) with the month between its arrows, the weekday initials, and six
' weeks of days. A week is one line of text with a center tab stop over
' each column, where a shape per day cost the opening 36 more creations,
' and the second to sixth weeks start as copies of the first. Marks sit on
' single days: fills behind the weeks for the date held and the day under
' the pointer, rings over them for today and, while the picker has the
' keys, a dashed one for the day the keys reached. Days of other months or
' outside DateRange read muted, the held date's digits take the accent's
' ink, and today's are bold. Each part is rewritten only when its own look
' changed.
Private Sub SyncCalendar(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim cardTop As Double
    Dim gridTop As Double
    Dim textSize As Double
    Dim gridStart As Double
    Dim heldCell As Long
    Dim todayCell As Long
    Dim cursorCell As Long
    Dim hoverCell As Long
    Dim hoverFill As Long
    Dim weekNo As Long
    Dim partShape As Shape

    If Not (mSelectOpen And mVisible) Then
        ' A first draw looks once for a card an earlier session left open,
        ' as a VBA reset leaves it, and sweeps that calendar away.
        If Not mAppliedValid Then
            On Error Resume Next
            Set partShape = hostSheet.Shapes(ShapeName & PART_SEPARATOR & "cb")
            On Error GoTo 0
            If Not partShape Is Nothing Then
                EnsureRowStates mAppliedRowStates, CAL_SLOTS
                mAppliedRowStates(1) = "?"
            End If
        End If
        DeleteCalendarParts hostSheet
        Exit Sub
    End If
    EnsureRowStates mAppliedRowStates, CAL_SLOTS
    textSize = mFontSize
    If textSize <= 0 Then textSize = themeValue.BaseFontSize
    cardTop = CalendarTop()
    If mAppliedRowStates(1) <> PartsState(themeValue) & ":" & CStr(cardTop) Then
        mAppliedRowStates(1) = PartsState(themeValue) & ":" & CStr(cardTop)
        Set partShape = EnsurePartShape(hostSheet, "cb", msoShapeRoundedRectangle)
        On Error Resume Next
        partShape.Adjustments(1) = 0.04
        On Error GoTo 0
        PlacePart partShape, mLeft, cardTop, CAL_WIDTH, CAL_DEPTH
        PaintPart partShape, themeValue.SurfaceColor, themeValue.BorderColor, 1
        partShape.OnAction = mAppliedOnAction
    End If
    SyncCalendarPart hostSheet, themeValue, 2, "ch", mLeft + CAL_PAD + CAL_CELL_W, _
        cardTop + CAL_PAD, 5 * CAL_CELL_W, CAL_HEAD_H, _
        Format$(mCalendarMonth, "mmmm yyyy"), -1, themeValue.OnSurfaceColor, -1, _
        True, textSize
    ' An arrow reads live while its month holds a day DateRange allows,
    ' muted past the range, as a list's pager does at its end.
    SyncCalendarPart hostSheet, themeValue, 3, "cp", mLeft + CAL_PAD, _
        cardTop + CAL_PAD, CAL_CELL_W, CAL_HEAD_H, ChrW(9664), _
        PartFill("cp", themeValue), IIf(CanTurnMonth(-1), themeValue.OnSurfaceColor, _
            themeValue.OnMutedColor), -1, False, textSize - 2
    SyncCalendarPart hostSheet, themeValue, 4, "cn", mLeft + CAL_PAD + 6 * CAL_CELL_W, _
        cardTop + CAL_PAD, CAL_CELL_W, CAL_HEAD_H, ChrW(9654), _
        PartFill("cn", themeValue), IIf(CanTurnMonth(1), themeValue.OnSurfaceColor, _
            themeValue.OnMutedColor), -1, False, textSize - 2
    gridStart = CalendarGridStart()
    gridTop = cardTop + CAL_PAD + CAL_HEAD_H + CAL_WEEK_H
    If mValue <> 0 Then heldCell = CalendarCellOf(CDate(mValue), gridStart)
    todayCell = CalendarCellOf(Date, gridStart)
    If ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId) Then
        cursorCell = CalendarCellOf(mCalendarCursor, gridStart)
    End If
    If Left$(mHoveredPart, 2) = "cd" Then
        hoverFill = PartFill(mHoveredPart, themeValue)
        If hoverFill >= 0 Then hoverCell = CLng(Val(Mid$(mHoveredPart, 3)))
        If hoverCell = heldCell Then hoverCell = 0
    End If
    ' The fills go down before the weeks, so the digits draw over them.
    SyncCalendarMark hostSheet, themeValue, CAL_SLOT_HELD, "cs", heldCell, gridTop, _
        themeValue.PrimaryColor, -1, False, True
    SyncCalendarMark hostSheet, themeValue, CAL_SLOT_HOVER, "cv", hoverCell, gridTop, _
        hoverFill, -1, False, True
    SyncCalendarWeekdays hostSheet, themeValue, cardTop, gridStart, textSize
    For weekNo = 1 To 6
        SyncCalendarWeek hostSheet, themeValue, weekNo, gridStart, gridTop, textSize - 1, _
            heldCell, todayCell
    Next weekNo
    ' The rings go over the weeks, clear of the digits. The cursor's ring
    ' stands in for today's, and the held date takes no today ring.
    If todayCell = heldCell Or todayCell = cursorCell Then todayCell = 0
    SyncCalendarMark hostSheet, themeValue, CAL_SLOT_TODAY, "ct", todayCell, gridTop, _
        -1, themeValue.PrimaryColor, False, False
    SyncCalendarMark hostSheet, themeValue, CAL_SLOT_CURSOR, "cc", cursorCell, gridTop, _
        -1, themeValue.OnSurfaceColor, True, False
End Sub

' The grid cell, 1 to 42, that shows a day; 0 when the six weeks miss it.
Private Function CalendarCellOf(ByVal shownDay As Date, ByVal gridStart As Double) As Long
    Dim dayIndex As Long

    dayIndex = CLng(CDbl(DayOnly(shownDay)) - gridStart)
    If dayIndex >= 0 And dayIndex < 42 Then CalendarCellOf = dayIndex + 1
End Function

' A mark on one day cell: a fill behind the weeks or a ring over them,
' hidden for cell 0. A fill is drawn with the calendar even while hidden,
' so the weeks stack over it; a ring waits for a day that needs one.
Private Sub SyncCalendarMark( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal stateSlot As Long, _
    ByVal partName As String, _
    ByVal cellNo As Long, _
    ByVal gridTop As Double, _
    ByVal fillRgb As Long, _
    ByVal ringRgb As Long, _
    ByVal ringDashed As Boolean, _
    ByVal behindWeeks As Boolean _
)
    Dim lookKey As String
    Dim placeKey As String
    Dim priorParts() As String
    Dim markShape As Shape
    Dim markMade As Boolean

    If cellNo = 0 Then
        Select Case mAppliedRowStates(stateSlot)
            Case "-"
                Exit Sub
            Case vbNullString
                If Not behindWeeks Then Exit Sub
        End Select
        Set markShape = EnsureCalendarMark(hostSheet, partName, markMade)
        markShape.Visible = msoFalse
        mAppliedRowStates(stateSlot) = "-"
        If markMade And behindWeeks Then RestackCalendarFill hostSheet
        Exit Sub
    End If
    lookKey = CStr(themeValue.ThemeRevision) & ":" & CStr(fillRgb) & ":" & CStr(ringRgb) & ":" & _
        CStr(ringDashed) & ":" & mAppliedOnAction
    placeKey = CStr(cellNo) & ":" & CStr(mLeft) & ":" & CStr(gridTop)
    If mAppliedRowStates(stateSlot) = lookKey & Chr$(3) & placeKey Then Exit Sub
    priorParts = Split(mAppliedRowStates(stateSlot) & Chr$(3), Chr$(3))
    Set markShape = EnsureCalendarMark(hostSheet, partName, markMade)
    If markMade And behindWeeks Then RestackCalendarFill hostSheet
    If priorParts(0) = "-" Then markShape.Visible = msoTrue
    mAppliedRowStates(stateSlot) = lookKey & Chr$(3) & placeKey
    markShape.Left = mLeft + CAL_PAD + ((cellNo - 1) Mod 7) * CAL_CELL_W + 1
    markShape.Top = gridTop + ((cellNo - 1) \ 7) * CAL_CELL_H + 1
    If priorParts(0) = lookKey And Not markMade Then Exit Sub
    markShape.Fill.Visible = BoolToMso(fillRgb >= 0)
    If fillRgb >= 0 Then markShape.Fill.ForeColor.RGB = fillRgb
    ApplyCalendarRing markShape, ringRgb, ringDashed
    markShape.OnAction = mAppliedOnAction
End Sub

' A fill made again after the weeks drew, as when a hand deleted it, lands
' on top of them and hides a day's digits: the weeks and the rings go back
' over it. On a calendar's first drawing the fills come first anyway.
Private Sub RestackCalendarFill(ByVal hostSheet As Worksheet)
    Dim weekNo As Long
    Dim ringPart As Variant

    If LenB(mAppliedRowStates(CAL_SLOT_WEEK1)) = 0 Then Exit Sub
    On Error Resume Next
    For weekNo = 1 To 6
        hostSheet.Shapes(ShapeName & PART_SEPARATOR & "cr" & weekNo).ZOrder msoBringToFront
    Next weekNo
    For Each ringPart In Array("ct", "cc")
        hostSheet.Shapes(ShapeName & PART_SEPARATOR & ringPart).ZOrder msoBringToFront
    Next ringPart
    On Error GoTo 0
End Sub

' A day mark's shape: found, or made at a day cell's size.
Private Function EnsureCalendarMark( _
    ByVal hostSheet As Worksheet, _
    ByVal partName As String, _
    ByRef markMade As Boolean _
) As Shape
    Dim markShape As Shape

    Set markShape = EnsurePartShape(hostSheet, partName, msoShapeRoundedRectangle, markMade)
    If markMade Then
        On Error Resume Next
        markShape.Adjustments(1) = 0.3
        On Error GoTo 0
        markShape.Width = CAL_CELL_W - 2
        markShape.Height = CAL_CELL_H - 2
    End If
    Set EnsureCalendarMark = markShape
End Function

' One week of days on one line: a tab before each day's number. A week
' rewrites its words and runs only when they changed: the plain ink
' first, then the muted runs, the held date's ink, and today's bold.
Private Sub SyncCalendarWeek( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal weekNo As Long, _
    ByVal gridStart As Double, _
    ByVal gridTop As Double, _
    ByVal textSize As Double, _
    ByVal heldCell As Long, _
    ByVal todayCell As Long _
)
    Dim weekWords As String
    Dim dayStarts(1 To 7) As Long
    Dim dayEnds(1 To 7) As Long
    Dim mutedDays As String
    Dim columnNo As Long
    Dim runFrom As Long
    Dim cellSerial As Double
    Dim cellDay As Date
    Dim heldColumn As Long
    Dim todayColumn As Long
    Dim frameKey As String
    Dim lookKey As String
    Dim stateSlot As Long
    Dim weekShape As Shape
    Dim weekMade As Boolean

    For columnNo = 1 To 7
        cellSerial = gridStart + (weekNo - 1) * 7 + columnNo - 1
        weekWords = weekWords & vbTab
        dayStarts(columnNo) = Len(weekWords) + 1
        ' A cell before 1 January 100 or after 31 December 9999 holds no
        ' day: it stays blank and reads as muted.
        If CalendarCellExists(cellSerial) Then
            cellDay = CDate(cellSerial)
            weekWords = weekWords & CStr(Day(cellDay))
            dayEnds(columnNo) = Len(weekWords)
            If Month(cellDay) = Month(mCalendarMonth) And DayInRange(cellDay) Then
                mutedDays = mutedDays & "0"
            Else
                mutedDays = mutedDays & "1"
            End If
        Else
            dayEnds(columnNo) = Len(weekWords)
            mutedDays = mutedDays & "1"
        End If
    Next columnNo
    If heldCell > 0 Then
        If (heldCell - 1) \ 7 + 1 = weekNo Then heldColumn = (heldCell - 1) Mod 7 + 1
    End If
    If todayCell > 0 Then
        If (todayCell - 1) \ 7 + 1 = weekNo Then todayColumn = (todayCell - 1) Mod 7 + 1
    End If
    stateSlot = CAL_SLOT_WEEK1 + weekNo - 1
    frameKey = CStr(themeValue.ThemeRevision) & ":" & CStr(mLeft) & ":" & CStr(gridTop) & ":" & _
        CStr(textSize) & ":" & mAppliedOnAction
    lookKey = weekWords & Chr$(2) & mutedDays & Chr$(2) & CStr(heldColumn) & Chr$(2) & _
        CStr(todayColumn) & Chr$(2) & CStr(themeValue.OnSurfaceColor) & ":" & _
        CStr(themeValue.OnMutedColor) & ":" & CStr(themeValue.OnPrimaryColor)
    If mAppliedRowStates(stateSlot) = frameKey & Chr$(3) & lookKey Then Exit Sub
    If Left$(mAppliedRowStates(stateSlot), Len(frameKey) + 1) = frameKey & Chr$(3) Then
        Set weekShape = EnsurePartShape(hostSheet, "cr" & weekNo, msoShapeRectangle, weekMade)
    End If
    If weekShape Is Nothing Or weekMade Then
        Set weekShape = PlaceCalendarWeek(hostSheet, themeValue, weekNo, gridTop, textSize, _
            frameKey)
    End If
    mAppliedRowStates(stateSlot) = frameKey & Chr$(3) & lookKey
    With weekShape.TextFrame2.TextRange
        .Text = weekWords
        .Font.Fill.ForeColor.RGB = themeValue.OnSurfaceColor
        .Font.Bold = msoFalse
        columnNo = 1
        Do While columnNo <= 7
            If Mid$(mutedDays, columnNo, 1) = "1" Then
                runFrom = columnNo
                Do While columnNo < 7
                    If Mid$(mutedDays, columnNo + 1, 1) <> "1" Then Exit Do
                    columnNo = columnNo + 1
                Loop
                If dayEnds(columnNo) >= dayStarts(runFrom) Then
                    .Characters(dayStarts(runFrom), dayEnds(columnNo) - dayStarts(runFrom) + 1) _
                        .Font.Fill.ForeColor.RGB = themeValue.OnMutedColor
                End If
            End If
            columnNo = columnNo + 1
        Loop
        If heldColumn > 0 Then
            .Characters(dayStarts(heldColumn), dayEnds(heldColumn) - dayStarts(heldColumn) + 1) _
                .Font.Fill.ForeColor.RGB = themeValue.OnPrimaryColor
        End If
        If todayColumn > 0 Then
            .Characters(dayStarts(todayColumn), _
                dayEnds(todayColumn) - dayStarts(todayColumn) + 1).Font.Bold = msoTrue
        End If
    End With
End Sub

' Places a week's line. A fresh week after the first copies the first,
' placed just before it in the same frame: the copy carries the margins,
' tab stops, font, and click, and costs a fraction of drawing them.
Private Function PlaceCalendarWeek( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal weekNo As Long, _
    ByVal gridTop As Double, _
    ByVal textSize As Double, _
    ByVal frameKey As String _
) As Shape
    Dim weekShape As Shape

    If weekNo > 1 And LenB(mAppliedRowStates(CAL_SLOT_WEEK1 + weekNo - 1)) = 0 Then
        If Left$(mAppliedRowStates(CAL_SLOT_WEEK1), Len(frameKey) + 1) = frameKey & Chr$(3) Then
            Set weekShape = CopyPartShape(hostSheet, _
                hostSheet.Shapes(ShapeName & PART_SEPARATOR & "cr1"), "cr" & weekNo)
            If Not weekShape Is Nothing Then
                weekShape.Left = mLeft + CAL_PAD
                weekShape.Top = gridTop + (weekNo - 1) * CAL_CELL_H + 1
                Set PlaceCalendarWeek = weekShape
                Exit Function
            End If
        End If
    End If
    Set weekShape = EnsurePartShape(hostSheet, "cr" & weekNo, msoShapeRectangle)
    PlacePart weekShape, mLeft + CAL_PAD, gridTop + (weekNo - 1) * CAL_CELL_H + 1, _
        7 * CAL_CELL_W, CAL_CELL_H - 2
    weekShape.Fill.Visible = msoFalse
    With weekShape.TextFrame2
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .WordWrap = msoFalse
        .TextRange.ParagraphFormat.Alignment = msoAlignLeft
        With .TextRange.Font
            .Name = themeValue.FontName
            .Size = textSize
        End With
    End With
    SetDayTabs weekShape
    weekShape.OnAction = mAppliedOnAction
    Set PlaceCalendarWeek = weekShape
End Function

' A tab stop centered on each of the calendar's seven day columns, for
' the week rows and the weekday names, whose words are tabbed.
Private Sub SetDayTabs(ByVal wordsShape As Shape)
    Dim dayNo As Long

    ClearTabStops wordsShape
    With wordsShape.TextFrame2.TextRange.ParagraphFormat.TabStops
        For dayNo = 1 To 7
            .Add msoTabStopCenter, (dayNo - 0.5) * CAL_CELL_W
        Next dayNo
    End With
End Sub

' The part a calendar state slot records, for the teardown.
Private Function CalendarSlotPart(ByVal stateSlot As Long) As String
    Select Case stateSlot
        Case CAL_SLOT_HELD
            CalendarSlotPart = "cs"
        Case CAL_SLOT_HOVER
            CalendarSlotPart = "cv"
        Case CAL_SLOT_TODAY
            CalendarSlotPart = "ct"
        Case CAL_SLOT_CURSOR
            CalendarSlotPart = "cc"
        Case Else
            CalendarSlotPart = "cr" & (stateSlot - CAL_SLOT_WEEK1 + 1)
    End Select
End Function

' The weekday initials: one shape whose center tab stops sit over the
' day columns, where seven shapes cost the opening six more creations.
Private Sub SyncCalendarWeekdays( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal cardTop As Double, _
    ByVal gridStart As Double, _
    ByVal textSize As Double _
)
    Dim weekWords As String
    Dim weekKey As String
    Dim dayNo As Long
    Dim weekShape As Shape

    ' Weekday counts from Sunday and WeekdayName from the system's first
    ' day unless told, so both are told: on a Monday-first system the
    ' names sat one column off the days. January 100's grid starts before
    ' the first day a Date holds; a week later names the same weekdays.
    If Not CalendarCellExists(gridStart) Then gridStart = gridStart + 7
    For dayNo = 1 To 7
        weekWords = weekWords & vbTab & _
            Left$(WeekdayName(Weekday(CDate(gridStart + dayNo - 1), vbSunday), True, _
            vbSunday), 2)
    Next dayNo
    weekKey = PartsState(themeValue) & ":" & CStr(cardTop) & ":" & weekWords & _
        ":" & CStr(textSize)
    If mAppliedRowStates(5) = weekKey Then Exit Sub
    mAppliedRowStates(5) = weekKey
    Set weekShape = EnsurePartShape(hostSheet, "cw", msoShapeRectangle)
    PlacePart weekShape, mLeft + CAL_PAD, cardTop + CAL_PAD + CAL_HEAD_H, 7 * CAL_CELL_W, _
        CAL_WEEK_H
    PaintPart weekShape, -1
    StyleTextPart weekShape, weekWords, msoAlignLeft, textSize - 2, False, _
        themeValue.OnMutedColor, themeValue
    SetDayTabs weekShape
    weekShape.OnAction = mAppliedOnAction
End Sub

' The hover look of a calendar part: a tint of the card under PointerEffects,
' otherwise no fill (-1).
Private Function PartFill(ByVal partName As String, ByVal themeValue As ReDimUI) As Long
    PartFill = PointerTint(themeValue.SurfaceColor, themeValue.OnSurfaceColor, partName)
    If PartFill = themeValue.SurfaceColor Then PartFill = -1
End Function

' One calendar header part, the month or an arrow: a rounded cell with
' centered text, written only when its look differs from what its slot
' recorded. A part whose place, size, and font held rewrites only the
' words, fill, ink, and ring that changed, as the month does when it turns.
Private Sub SyncCalendarPart( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal stateSlot As Long, _
    ByVal partName As String, _
    ByVal partLeft As Double, _
    ByVal partTop As Double, _
    ByVal partWidth As Double, _
    ByVal partHeight As Double, _
    ByVal partWords As String, _
    ByVal fillRgb As Long, _
    ByVal inkRgb As Long, _
    ByVal ringRgb As Long, _
    ByVal wordsBold As Boolean, _
    ByVal textSize As Double, _
    Optional ByVal ringDashed As Boolean _
)
    Dim frameKey As String
    Dim lookKey As String
    Dim priorParts() As String
    Dim priorLook() As String
    Dim partShape As Shape
    Dim partMade As Boolean

    frameKey = CStr(themeValue.ThemeRevision) & ":" & CStr(partLeft) & ":" & CStr(partTop) & _
        ":" & CStr(partWidth) & ":" & CStr(partHeight) & ":" & CStr(textSize) & ":" & _
        mAppliedOnAction
    lookKey = partWords & Chr$(2) & CStr(fillRgb) & Chr$(2) & CStr(inkRgb) & Chr$(2) & _
        CStr(ringRgb) & Chr$(2) & CStr(wordsBold) & Chr$(2) & CStr(ringDashed)
    If mAppliedRowStates(stateSlot) = frameKey & Chr$(3) & lookKey Then Exit Sub
    priorParts = Split(mAppliedRowStates(stateSlot) & Chr$(3), Chr$(3))
    mAppliedRowStates(stateSlot) = frameKey & Chr$(3) & lookKey
    Set partShape = EnsurePartShape(hostSheet, partName, msoShapeRoundedRectangle, partMade)
    If priorParts(0) = frameKey And Not partMade Then
        priorLook = Split(priorParts(1) & String$(5, Chr$(2)), Chr$(2))
        If priorLook(1) <> CStr(fillRgb) Then
            partShape.Fill.Visible = BoolToMso(fillRgb >= 0)
            If fillRgb >= 0 Then partShape.Fill.ForeColor.RGB = fillRgb
        End If
        If priorLook(3) <> CStr(ringRgb) Or priorLook(5) <> CStr(ringDashed) Then
            ApplyCalendarRing partShape, ringRgb, ringDashed
        End If
        With partShape.TextFrame2.TextRange
            If priorLook(0) <> partWords Then .Text = partWords
            If priorLook(2) <> CStr(inkRgb) Or priorLook(0) <> partWords Then
                .Font.Fill.ForeColor.RGB = inkRgb
            End If
            If priorLook(4) <> CStr(wordsBold) Or priorLook(0) <> partWords Then
                .Font.Bold = BoolToMso(wordsBold)
            End If
        End With
        Exit Sub
    End If
    On Error Resume Next
    partShape.Adjustments(1) = 0.3
    On Error GoTo 0
    PlacePart partShape, partLeft, partTop, partWidth, partHeight
    partShape.Fill.Visible = BoolToMso(fillRgb >= 0)
    If fillRgb >= 0 Then partShape.Fill.ForeColor.RGB = fillRgb
    ApplyCalendarRing partShape, ringRgb, ringDashed
    StyleTextPart partShape, partWords, msoAlignCenter, textSize, wordsBold, inkRgb, themeValue
    partShape.OnAction = mAppliedOnAction
End Sub

Private Sub ApplyCalendarRing( _
    ByVal partShape As Shape, _
    ByVal ringRgb As Long, _
    ByVal ringDashed As Boolean _
)
    partShape.Line.Visible = BoolToMso(ringRgb >= 0)
    If ringRgb < 0 Then Exit Sub
    partShape.Line.ForeColor.RGB = ringRgb
    partShape.Line.Weight = 1.25
    If ringDashed Then
        partShape.Line.DashStyle = msoLineDash
    Else
        partShape.Line.DashStyle = msoLineSolid
    End If
End Sub

' A closed calendar leaves no shapes behind. A close drops the parts its
' slots say were drawn; the sweep of a calendar an earlier session left
' open drops every name, and the day cells releases before 1.0.1 drew.
Private Sub DeleteCalendarParts(ByVal hostSheet As Worksheet)
    Dim partNo As Long
    Dim partHeld As Boolean
    Dim sweeping As Boolean

    On Error Resume Next
    partHeld = (LenB(mAppliedRowStates(1)) > 0)
    sweeping = (mAppliedRowStates(1) = "?")
    On Error GoTo 0
    If Not partHeld Then Exit Sub
    ' The picker stops ticking with its calendar closed.
    OwnerApp.TickablesChanged
    On Error Resume Next
    DropPart hostSheet, "cb"
    DropPart hostSheet, "ch"
    DropPart hostSheet, "cp"
    DropPart hostSheet, "cn"
    DropPart hostSheet, "cw"
    For partNo = CAL_SLOT_HELD To CAL_SLOTS
        If sweeping Or LenB(mAppliedRowStates(partNo)) > 0 Then
            DropPart hostSheet, CalendarSlotPart(partNo)
        End If
    Next partNo
    If sweeping Then
        For partNo = 1 To 42
            DropPart hostSheet, "cd" & partNo
        Next partNo
    End If
    On Error GoTo 0
    Erase mAppliedRowStates
End Sub

' The tab a Tabs control shows: its value held to its tabs, the first
' when the value is out of range, and 0 with no tabs.
Private Function ShownTab() As Long
    Dim tabTotal As Long

    tabTotal = ItemCount
    If tabTotal = 0 Then Exit Function
    ShownTab = CLng(mValue)
    If ShownTab < 1 Or ShownTab > tabTotal Then ShownTab = 1
End Function

' For the panels: the tab shown, 0 while the Tabs control is hidden, and
' -1 for any other kind.
Friend Property Get PanelTab() As Long
    If mKind = KIND_TABS Then
        If mVisible Then PanelTab = ShownTab()
    ElseIf mKind = KIND_EXPANDER Then
        ' An open expander shows its one panel.
        If mVisible And mChecked Then PanelTab = 1
    Else
        PanelTab = -1
    End If
End Property

Friend Property Get TabOwnerId() As String
    TabOwnerId = mTabOwnerId
End Property

' The stack the control flows in, "" for none.
Friend Property Get StackOwnerId() As String
    StackOwnerId = mStackId
End Property

' Whether the control has been drawn.
Friend Property Get HasDrawn() As Boolean
    HasDrawn = mAppliedValid
End Property

' Whether a part is a row of this list numbered past the rows it draws
' now: a radio group's circle, dot, or caption, a check list's box or
' caption, a tab, or a skeleton bar.
Friend Function RowPartStale(ByVal partName As String) As Boolean
    Dim digitsAt As Long
    Dim rowLetters As String
    Dim rowDigits As String

    For digitsAt = 1 To Len(partName)
        If Mid$(partName, digitsAt, 1) Like "#" Then Exit For
    Next digitsAt
    If digitsAt = 1 Or digitsAt > Len(partName) Then Exit Function
    rowLetters = LCase$(Left$(partName, digitsAt - 1))
    rowDigits = Mid$(partName, digitsAt)
    If Len(rowDigits) > 9 Or Not rowDigits Like String$(Len(rowDigits), "#") Then Exit Function
    Select Case mKind
        Case KIND_RADIO
            If rowLetters <> "c" And rowLetters <> "d" And rowLetters <> "t" Then Exit Function
        Case KIND_CHECKLIST
            If rowLetters <> "b" And rowLetters <> "t" Then Exit Function
        Case KIND_TABS
            If rowLetters <> "tb" Then Exit Function
        Case KIND_SKELETON
            If rowLetters <> "sk" Then Exit Function
        Case Else
            Exit Function
    End Select
    RowPartStale = (CLng(rowDigits) > mAppliedOptionCount)
End Function

Friend Property Get TabShut() As Boolean
    TabShut = mTabShut
End Property

' Whether this control's tab is hidden while panelNow shows; a panel of
' no Tabs control (-1) is never hidden.
Friend Function TabShutUnder(ByVal panelNow As Long) As Boolean
    If panelNow < 0 Then Exit Function
    TabShutUnder = (mTabNumber <> panelNow)
End Function

' Hides the control while its tab is not the one shown, keeping the
' visibility it has apart from the tab, and gives it back when its tab
' shows. A list open on a panel that hides closes.
Private Sub RefreshTabShut(ByVal hostApp As ReDimUI)
    Dim shutNow As Boolean

    If LenB(mTabOwnerId) > 0 Then
        shutNow = TabShutUnder(hostApp.ShownTabOf(mTabOwnerId))
    End If
    ' A hidden stack hides its members as a hidden tab does.
    If Not shutNow And LenB(mStackId) > 0 Then
        shutNow = hostApp.StackHidden(mStackId)
    End If
    If shutNow = mTabShut Then Exit Sub
    If shutNow Then
        mVisibleBeforeTab = mVisible
        mVisible = False
        mSelectOpen = False
        mListHighlight = 0
    Else
        mVisible = mVisibleBeforeTab
    End If
    mTabShut = shutNow
End Sub

' After a Tabs control draws: when the tab its panels show for changed,
' the controls that change with it re-apply.
Private Sub SyncTabPanels(ByVal hostApp As ReDimUI)
    Dim panelNow As Long

    panelNow = PanelTab
    If panelNow = mAppliedPanelTab Then Exit Sub
    mAppliedPanelTab = panelNow
    hostApp.ReapplyTabMembers mComponentId, panelNow
End Sub

Private Function SelectTab(ByVal hostApp As ReDimUI, ByVal tabNumber As Long) As Boolean
    If tabNumber < 1 Or tabNumber > ItemCount Then Exit Function
    If tabNumber = ShownTab() Then Exit Function
    TakeItem hostApp, tabNumber
    SelectTab = True
End Function

' A radio group's or check list's row pitch and the rows it shows at
' once: every row while each gets LIST_ROW_MIN points or more, else a
' window of as many rows as fit at that height, which the paging arrows
' at the right edge and the keys move through.
Private Sub RowListLayout( _
    ByVal rowTotal As Long, _
    ByVal headerRows As Long, _
    ByRef rowPitch As Double, _
    ByRef windowRows As Long _
)
    windowRows = rowTotal
    rowPitch = mHeight / (rowTotal + headerRows)
    If rowPitch >= LIST_ROW_MIN Or rowTotal <= 1 Then Exit Sub
    windowRows = Int(mHeight / LIST_ROW_MIN) - headerRows
    If windowRows < 1 Then windowRows = 1
    rowPitch = mHeight / (windowRows + headerRows)
End Sub

' The rows a radio group or check list windows over: its items, or the
' check list's rows that show under its filter; and the window's size.
Private Sub RowListWindow(ByRef shownTotal As Long, ByRef windowRows As Long)
    Dim rowPitch As Double
    Dim headerRows As Long

    If mKind = KIND_CHECKLIST Then
        shownTotal = PanelShownCount(0)
        If mSelectAllRow Then headerRows = 1
    Else
        shownTotal = ItemCount
    End If
    If ItemCount = 0 Then Exit Sub
    RowListLayout ItemCount, headerRows, rowPitch, windowRows
End Sub

' A paging arrow's click or held repeat: the window moves by its height
' less one row, and stops at the ends.
Private Sub PageRowList(ByVal pageDown As Boolean)
    Dim shownTotal As Long
    Dim windowRows As Long
    Dim offsetBefore As Long

    RowListWindow shownTotal, windowRows
    If windowRows < 1 Then Exit Sub
    offsetBefore = mListOffset
    If pageDown Then
        mListOffset = mListOffset + IIf(windowRows > 1, windowRows - 1, 1)
    Else
        mListOffset = mListOffset - IIf(windowRows > 1, windowRows - 1, 1)
    End If
    If mListOffset > shownTotal - windowRows Then mListOffset = shownTotal - windowRows
    If mListOffset < 0 Then mListOffset = 0
    If mListOffset <> offsetBefore Then Touch
End Sub

' Moves the window just far enough to show a row, by its position among
' the rows shown, or to the top for a check list's select-all header (0);
' a key that moves the selection or cursor calls it.
Private Sub RevealListRow(ByVal shownPosition As Long)
    Dim shownTotal As Long
    Dim windowRows As Long

    Dim offsetBefore As Long

    RowListWindow shownTotal, windowRows
    If windowRows < 1 Then Exit Sub
    offsetBefore = mListOffset
    If shownPosition < 1 Then
        mListOffset = 0
    ElseIf shownPosition > mListOffset + windowRows Then
        mListOffset = shownPosition - windowRows
    ElseIf shownPosition <= mListOffset Then
        mListOffset = shownPosition - 1
    End If
    If mListOffset <> offsetBefore Then Touch
End Sub

' Hides a part a windowed list drew for a row now outside its window,
' when the part exists; one the app knows it never drew costs no lookup.
Private Sub HideRowPart(ByVal hostSheet As Worksheet, ByVal partName As String)
    Dim partShape As Shape

    Set partShape = OwnerApp.DrawnShape(hostSheet, ShapeName & PART_SEPARATOR & partName)
    If Not partShape Is Nothing Then partShape.Visible = msoFalse
End Sub

' One circle-and-caption row per item. The selected row's circle fills with
' the accent and carries an inner dot part. The group's frame (its place,
' look, and items) draws every row afresh when it changes; otherwise each
' row keeps a key of its place in the window, its pick, and the pointer,
' so an arrow key or a hover rewrites only the rows it touches, and a row
' that stays in place changes only its circle's edge and dot.
Private Sub ApplyRadioGroup( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim rowTotal As Long
    Dim rowPitch As Double
    Dim rowTop As Double
    Dim idx As Long
    Dim ring As Shape
    Dim captionShape As Shape
    Dim dot As Shape
    Dim circleSize As Double
    Dim ringTop As Double
    Dim isPicked As Boolean
    Dim windowRows As Long
    Dim windowed As Boolean
    Dim rowPos As Long
    Dim rowTextRoom As Double
    Dim fullPass As Boolean
    Dim rowKey As String
    Dim priorKey As String
    Dim priorStates() As String
    Dim priorTop As Long
    Dim wasDrawn As Boolean
    Dim rowKept As Boolean
    Dim ringCreated As Boolean
    Dim dotCreated As Boolean
    Dim captionCreated As Boolean

    If Not mItems Is Nothing Then rowTotal = mItems.Count
    If rowTotal = 0 Then
        ' An emptied group takes its rows down, and draws them afresh when
        ' items come back. The first ring is the control's own shape.
        mainShape.Visible = msoFalse
        If mAppliedOptionCount > 0 Then
            DropPart hostSheet, "d1"
            DropPart hostSheet, "t1"
            For idx = 2 To mAppliedOptionCount
                DropPart hostSheet, "c" & idx
                DropPart hostSheet, "d" & idx
                DropPart hostSheet, "t" & idx
            Next idx
            mAppliedOptionCount = 0
        End If
        DropRowScroller hostSheet
        mAppliedExtrasSig = vbNullString
        Erase mAppliedRowStates
        Exit Sub
    End If
    RowListLayout rowTotal, 0, rowPitch, windowRows
    windowed = (windowRows < rowTotal)
    If mListOffset > rowTotal - windowRows Then mListOffset = rowTotal - windowRows
    If mListOffset < 0 Or Not windowed Then mListOffset = 0
    fullPass = Not ExtrasCurrent(PartsState(themeValue) & ":" & DisabledItemsSig() & _
        JoinedSig(mItems))
    If fullPass Then
        ' The row states drawn under the old frame say which rows exist to
        ' hide; none are known after the main shape was made anew.
        On Error Resume Next
        priorTop = UBound(mAppliedRowStates)
        On Error GoTo 0
        If priorTop > 0 Then priorStates = mAppliedRowStates
        ReDim mAppliedRowStates(1 To rowTotal)
    Else
        EnsureRowStates mAppliedRowStates, rowTotal
    End If
    circleSize = rowPitch - 6
    If circleSize > 14 Then circleSize = 14
    If circleSize < 10 Then circleSize = 10
    rowTextRoom = mWidth - circleSize - 8
    If windowed Then rowTextRoom = rowTextRoom - PAGER_TARGET - 6
    For idx = 1 To rowTotal
        ' A windowed group draws the rows in its window and hides the rest.
        rowPos = idx - mListOffset
        If rowPos < 1 Or rowPos > windowRows Then
            rowKey = "~"
        Else
            isPicked = (idx = CLng(mValue))
            rowKey = CStr(isPicked) & CStr(PointerOn("row" & idx)) & Chr$(3) & CStr(rowPos)
        End If
        priorKey = mAppliedRowStates(idx)
        If rowKey = priorKey Then GoTo RowDrawn
        mAppliedRowStates(idx) = rowKey
        If rowKey = "~" Then
            ' Only a row drawn before has parts to hide: under this frame,
            ' under the one before it, or, with no states known, possibly any.
            wasDrawn = LenB(priorKey) > 0
            If fullPass Then
                If priorTop = 0 Then
                    wasDrawn = True
                ElseIf idx <= priorTop Then
                    If LenB(priorStates(idx)) > 0 And priorStates(idx) <> "~" Then wasDrawn = True
                End If
            End If
            If wasDrawn Then
                If idx = 1 Then
                    mainShape.Visible = msoFalse
                Else
                    HideRowPart hostSheet, "c" & idx
                End If
                HideRowPart hostSheet, "d" & idx
                HideRowPart hostSheet, "t" & idx
            End If
            GoTo RowDrawn
        End If
        ringCreated = False
        If idx = 1 Then
            Set ring = mainShape
        Else
            Set ring = EnsurePartShape(hostSheet, "c" & idx, msoShapeOval, ringCreated)
        End If
        Set dot = EnsurePartShape(hostSheet, "d" & idx, msoShapeOval, dotCreated)
        rowTop = mTop + (rowPos - 1) * rowPitch
        ringTop = rowTop + (rowPitch - circleSize) / 2
        ' A row drawn under this frame and still shown keeps its look: a
        ' scroll moves its parts, and the pick or the pointer restyles its
        ' circle. A part made anew, after something deleted it, draws the
        ' whole row.
        rowKept = (Not fullPass And LenB(priorKey) > 0 And priorKey <> "~")
        If rowKept Then rowKept = Not (ringCreated Or dotCreated)
        If rowKept And RowKeyPlace(priorKey) <> RowKeyPlace(rowKey) Then
            Set captionShape = EnsurePartShape(hostSheet, "t" & idx, msoShapeRectangle, _
                captionCreated)
            If captionCreated Then
                rowKept = False
            Else
                PlacePart ring, mLeft, ringTop, circleSize, circleSize
                PlacePart dot, mLeft + circleSize * 0.3, ringTop + circleSize * 0.3, _
                    circleSize * 0.4, circleSize * 0.4
                PlacePart captionShape, mLeft + circleSize + 8, rowTop, rowTextRoom, rowPitch
            End If
        End If
        If rowKept Then
            StyleRadioRing ring, themeValue, idx, isPicked
            dot.Visible = BoolToMso(mVisible And isPicked)
            GoTo RowDrawn
        End If
        PlacePart ring, mLeft, ringTop, circleSize, circleSize
        ring.Fill.Visible = msoTrue
        ring.Fill.ForeColor.RGB = themeValue.SurfaceColor
        ring.Line.Visible = msoTrue
        StyleRadioRing ring, themeValue, idx, isPicked
        ShowPart ring, BoolToMso(mVisible)
        PlacePart dot, mLeft + circleSize * 0.3, ringTop + circleSize * 0.3, _
            circleSize * 0.4, circleSize * 0.4
        dot.Fill.Visible = msoTrue
        If mEnabled Then
            dot.Fill.ForeColor.RGB = ResolveFill(themeValue)
        Else
            dot.Fill.ForeColor.RGB = themeValue.OnMutedColor
        End If
        dot.Line.Visible = msoFalse
        ShowPart dot, BoolToMso(mVisible And isPicked)
        Set captionShape = EnsurePartShape(hostSheet, "t" & idx, msoShapeRectangle)
        PlacePart captionShape, mLeft + circleSize + 8, rowTop, rowTextRoom, rowPitch
        StyleCaptionPart captionShape, _
            FittedCaption(OneLineWords(ItemAt(idx)), rowTextRoom, themeValue), themeValue
        ' A disabled item reads muted and takes no clicks.
        If Not ItemPickable(idx) Then
            captionShape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = themeValue.OnMutedColor
        End If
        ShowPart captionShape, BoolToMso(mVisible)
RowDrawn:
    Next idx
    ' Rows beyond the current item count are leftovers from a longer list.
    For idx = rowTotal + 1 To mAppliedOptionCount
        DropPart hostSheet, "c" & idx
        DropPart hostSheet, "d" & idx
        DropPart hostSheet, "t" & idx
    Next idx
    mAppliedOptionCount = rowTotal
    If windowed Or LenB(mAppliedRowScrollSig) > 0 Then
        ApplyTransferScroller hostSheet, themeValue, "lu", "ld", mLeft, mTop, _
            mWidth, mHeight, rowTotal, mListOffset, windowRows, mAppliedRowScrollSig
    End If
End Sub

' A radio row's circle edge: in the accent when picked, the primary color
' under the pointer, the border otherwise, and the border on an item out
' of reach, picked or not.
Private Sub StyleRadioRing( _
    ByVal ring As Shape, _
    ByVal themeValue As ReDimUI, _
    ByVal itemNo As Long, _
    ByVal isPicked As Boolean _
)
    If isPicked And mEnabled Then
        ring.Line.ForeColor.RGB = ResolveFill(themeValue)
        ring.Line.Weight = 1.5
    ElseIf PointerOn("row" & itemNo) Then
        ring.Line.ForeColor.RGB = themeValue.PrimaryColor
        ring.Line.Weight = 1.25
    Else
        ring.Line.ForeColor.RGB = themeValue.BorderColor
        ring.Line.Weight = 1.25
    End If
    If Not ItemPickable(itemNo) Then ring.Line.ForeColor.RGB = themeValue.BorderColor
End Sub

' A list row key's place in the window, the text after its last Chr$(3);
' "" for a key with none.
Private Function RowKeyPlace(ByVal rowKey As String) As String
    Dim splitAt As Long

    splitAt = InStrRev(rowKey, Chr$(3))
    If splitAt > 0 Then RowKeyPlace = Mid$(rowKey, splitAt + 1)
End Function

' A list row key without its place: what the row shows.
Private Function RowKeyLook(ByVal rowKey As String) As String
    Dim splitAt As Long

    splitAt = InStrRev(rowKey, Chr$(3))
    If splitAt > 0 Then
        RowKeyLook = Left$(rowKey, splitAt - 1)
    Else
        RowKeyLook = rowKey
    End If
End Function

' Takes a windowed list's paging arrows down.
Private Sub DropRowScroller(ByVal hostSheet As Worksheet)
    If LenB(mAppliedRowScrollSig) = 0 Then Exit Sub
    mAppliedRowScrollSig = vbNullString
    DropPart hostSheet, "lu"
    DropPart hostSheet, "ld"
End Sub

' One box-and-caption row per item, any number checked, plus an optional
' select-all header whose box reads empty, checked, or dashed for mixed.
' The layout key covers what every row shares; when it changes, every
' row is rewritten. Otherwise a row whose check changed rewrites its box
' state and one whose caption changed rewrites its text, so a toggle
' costs one box and the header instead of the list.
Private Sub ApplyCheckListParts( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim rowTotal As Long
    Dim headerRows As Long
    Dim rowPitch As Double
    Dim rowTop As Double
    Dim idx As Long
    Dim box As Shape
    Dim captionShape As Shape
    Dim boxSize As Double
    Dim checkedTotal As Long
    Dim layoutKey As String
    Dim rowKey As String
    Dim priorKey As String
    Dim headerKey As String
    Dim headerText As String
    Dim boxCreated As Boolean
    Dim captionCreated As Boolean
    Dim fullPass As Boolean
    Dim checkedFlags() As Boolean
    Dim shownAt() As Long
    Dim shownTotal As Long
    Dim cursorAt As Long
    Dim entry As Variant
    Dim windowRows As Long
    Dim windowed As Boolean
    Dim rowPos As Long
    Dim rowTextRoom As Double
    Dim priorStates() As String
    Dim priorTop As Long
    Dim wasDrawn As Boolean

    EnsureCheckedSet
    If Not mItems Is Nothing Then rowTotal = mItems.Count
    If rowTotal = 0 Then
        DropRowScroller hostSheet
        SyncKeyCursor hostSheet, themeValue, False, 0, 0, 0, 0
        ' An emptied list takes its rows and select-all header down, and
        ' draws them afresh when items come back. The first box is the
        ' control's own shape.
        mainShape.Visible = msoFalse
        If mAppliedOptionCount > 0 Or LenB(mAppliedCheckHeaderSig) > 0 Then
            DropPart hostSheet, "t1"
            For idx = 2 To mAppliedOptionCount
                DropPart hostSheet, "b" & idx
                DropPart hostSheet, "t" & idx
            Next idx
            DropPart hostSheet, "mb"
            DropPart hostSheet, "mt"
            mAppliedOptionCount = 0
            mAppliedCheckSig = vbNullString
            mAppliedCheckHeaderSig = vbNullString
        End If
        Exit Sub
    End If
    PruneIndexSet mCheckedSet, rowTotal
    ' A filter lays the rows out anew: it is part of the layout.
    layoutKey = PartsState(themeValue) & ":" & CStr(mSelectAllRow) & _
        ":" & CStr(rowTotal) & Chr$(1) & mPanelFilter(0)
    fullPass = Not (mAppliedValid And layoutKey = mAppliedCheckSig)
    If fullPass Then
        ' The row states drawn under the old layout say which rows exist
        ' to hide; none are known after a Render.
        On Error Resume Next
        priorTop = UBound(mAppliedRowStates)
        On Error GoTo 0
        If priorTop > 0 Then priorStates = mAppliedRowStates
        mAppliedCheckSig = layoutKey
        mAppliedCheckHeaderSig = vbNullString
        ReDim mAppliedRowStates(1 To rowTotal)
    End If
    ReDim checkedFlags(1 To rowTotal)
    For Each entry In mCheckedSet
        checkedFlags(CLng(entry)) = True
    Next entry
    ' Each item's row under the filter, 0 when hidden; the header counts
    ' the rows that show.
    ReDim shownAt(1 To rowTotal)
    shownTotal = PanelShownCount(0)
    For idx = 1 To shownTotal
        shownAt(PanelShownItem(0, idx)) = idx
    Next idx
    If LenB(mPanelFilter(0)) = 0 Then
        checkedTotal = mCheckedSet.Count
    Else
        For idx = 1 To rowTotal
            If shownAt(idx) > 0 And checkedFlags(idx) Then checkedTotal = checkedTotal + 1
        Next idx
    End If
    headerRows = 0
    If mSelectAllRow Then headerRows = 1
    RowListLayout rowTotal, headerRows, rowPitch, windowRows
    windowed = (windowRows < rowTotal)
    If mListOffset > shownTotal - windowRows Then mListOffset = shownTotal - windowRows
    If mListOffset < 0 Or Not windowed Then mListOffset = 0
    rowTextRoom = mWidth - 8
    If windowed Then rowTextRoom = rowTextRoom - PAGER_TARGET - 6
    boxSize = rowPitch - 6
    If boxSize > 14 Then boxSize = 14
    If boxSize < 10 Then boxSize = 10

    If mSelectAllRow Then
        If LenB(mPanelFilter(0)) = 0 Then
            headerText = Phrase(UI_SELECT_ALL, checkedTotal, shownTotal)
        Else
            headerText = Phrase(UI_SELECT_ALL_FILTERED, mPanelFilter(0), checkedTotal, shownTotal)
        End If
        headerText = FittedCaption(headerText, mWidth - boxSize - 8, themeValue)
        headerKey = CStr(checkedTotal) & "/" & CStr(shownTotal) & _
            CStr(PointerLookCode("row0")) & Chr$(1) & headerText
        priorKey = mAppliedCheckHeaderSig
        If headerKey <> priorKey Then
            mAppliedCheckHeaderSig = headerKey
            Set box = EnsurePartShape( _
                hostSheet, "mb", msoShapeRoundedRectangle, boxCreated)
            Set captionShape = EnsurePartShape( _
                hostSheet, "mt", msoShapeRectangle, captionCreated)
            If LenB(priorKey) > 0 And Not (boxCreated Or captionCreated) Then
                StyleCheckBoxState box, boxSize, themeValue, _
                    (checkedTotal = shownTotal And shownTotal > 0), (checkedTotal > 0), _
                    "row0"
                captionShape.TextFrame2.TextRange.Text = headerText
            Else
                On Error Resume Next
                box.Adjustments(1) = 0.2
                On Error GoTo 0
                StyleCheckBoxFace box, boxSize, mTop, rowPitch, themeValue, _
                    (checkedTotal = shownTotal And shownTotal > 0), (checkedTotal > 0), _
                    "row0"
                PlacePart captionShape, mLeft + boxSize + 8, mTop, mWidth - boxSize - 8, _
                    rowPitch
                StyleCaptionPart captionShape, headerText, themeValue
                ShowPart captionShape, BoolToMso(mVisible)
            End If
        End If
    ElseIf fullPass Then
        DropPart hostSheet, "mb"
        DropPart hostSheet, "mt"
    End If

    For idx = 1 To rowTotal
        ' The first character carries the box state: checked adds 1, the
        ' pointer on the row 2, and pressing it 4 more; the row's place in
        ' the window ends the key.
        ' A row the filter hides, or a windowed list's row outside its
        ' window, keys as "~".
        rowPos = shownAt(idx) - mListOffset
        If shownAt(idx) = 0 Or rowPos < 1 Or rowPos > windowRows Then
            rowKey = "~"
        Else
            rowKey = CStr(IIf(checkedFlags(idx), 1, 0) + PointerLookCode("row" & idx)) & _
                ItemAt(idx) & Chr$(3) & CStr(rowPos)
        End If
        priorKey = mAppliedRowStates(idx)
        If rowKey = "~" And priorKey <> "~" Then
            mAppliedRowStates(idx) = rowKey
            ' Only a row drawn before has parts to hide: under this layout,
            ' under the one before it, or, after a Render, possibly any.
            wasDrawn = (LenB(priorKey) > 0 Or idx = 1)
            If fullPass Then
                If priorTop = 0 Then
                    wasDrawn = True
                ElseIf idx <= priorTop Then
                    If LenB(priorStates(idx)) > 0 And priorStates(idx) <> "~" Then wasDrawn = True
                End If
            End If
            If wasDrawn Then
                If idx = 1 Then
                    mainShape.Visible = msoFalse
                Else
                    HideRowPart hostSheet, "b" & idx
                End If
                HideRowPart hostSheet, "t" & idx
            End If
        ElseIf rowKey <> priorKey And rowKey <> "~" Then
            mAppliedRowStates(idx) = rowKey
            rowTop = mTop + (rowPos - 1 + headerRows) * rowPitch
            boxCreated = False
            If idx = 1 Then
                Set box = mainShape
            Else
                Set box = EnsurePartShape( _
                    hostSheet, "b" & idx, msoShapeRoundedRectangle, boxCreated)
            End If
            Set captionShape = EnsurePartShape( _
                hostSheet, "t" & idx, msoShapeRectangle, captionCreated)
            If LenB(priorKey) > 0 And priorKey <> "~" _
                And Not (boxCreated Or captionCreated) Then
                ' Drawn under this layout: a row a scroll moved takes its
                ' new place, where each drew in full, 16 ms a row scrolled
                ' in a list of 40; then only the box state or the caption
                ' text that changed is rewritten.
                If RowKeyPlace(priorKey) <> RowKeyPlace(rowKey) Then
                    PlacePart box, mLeft, rowTop + (rowPitch - boxSize) / 2, boxSize, boxSize
                    PlacePart captionShape, mLeft + boxSize + 8, rowTop, _
                        rowTextRoom - boxSize, rowPitch
                End If
                If Left$(priorKey, 1) <> Left$(rowKey, 1) Then
                    StyleCheckBoxState box, boxSize, themeValue, _
                        checkedFlags(idx), checkedFlags(idx), "row" & idx
                End If
                If Mid$(RowKeyLook(priorKey), 2) <> Mid$(RowKeyLook(rowKey), 2) Then
                    captionShape.TextFrame2.TextRange.Text = _
                        FittedCaption(OneLineWords(ItemAt(idx)), rowTextRoom - boxSize, themeValue)
                End If
            Else
                If idx > 1 Then
                    On Error Resume Next
                    box.Adjustments(1) = 0.2
                    On Error GoTo 0
                End If
                StyleCheckBoxFace box, boxSize, rowTop, rowPitch, themeValue, _
                    checkedFlags(idx), checkedFlags(idx), "row" & idx
                PlacePart captionShape, mLeft + boxSize + 8, rowTop, rowTextRoom - boxSize, _
                    rowPitch
                StyleCaptionPart captionShape, _
                    FittedCaption(OneLineWords(ItemAt(idx)), rowTextRoom - boxSize, themeValue), _
                    themeValue
                ShowPart captionShape, BoolToMso(mVisible)
            End If
        End If
    Next idx
    If windowed Or LenB(mAppliedRowScrollSig) > 0 Then
        ApplyTransferScroller hostSheet, themeValue, "lu", "ld", mLeft, _
            mTop + headerRows * rowPitch, mWidth, mHeight - headerRows * rowPitch, _
            shownTotal, mListOffset, windowRows, mAppliedRowScrollSig
    End If
    If fullPass Then
        For idx = rowTotal + 1 To mAppliedOptionCount
            DropPart hostSheet, "b" & idx
            DropPart hostSheet, "t" & idx
        Next idx
        mAppliedOptionCount = rowTotal
    End If
    If mKeyRow > rowTotal Then mKeyRow = rowTotal
    If mKeyRow < 1 - headerRows Then mKeyRow = 1
    ' The cursor's place in the window, 0 while its row is out of view.
    cursorAt = 0
    If mKeyRow >= 1 Then
        If shownAt(mKeyRow) > 0 Then cursorAt = shownAt(mKeyRow) - mListOffset
        If cursorAt < 1 Or cursorAt > windowRows Then cursorAt = 0
    End If
    SyncKeyCursor hostSheet, themeValue, _
        ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId) And mVisible _
            And (mKeyRow = 0 Or cursorAt > 0), _
        mLeft - 2, mTop + (cursorAt - 1 + headerRows) * rowPitch, _
        mWidth + 4, rowPitch
End Sub

' The parts of a checkbox face that follow its state: fill, border, and
' glyph text, size, and ink. Geometry and glyph layout stay as
' StyleCheckBoxFace left them, since shape text keeps its formatting
' across a change to or from empty text.
Private Sub StyleCheckBoxState( _
    ByVal box As Shape, _
    ByVal boxSize As Double, _
    ByVal themeValue As ReDimUI, _
    ByVal fullState As Boolean, _
    ByVal partialState As Boolean, _
    ByVal pointerPart As String _
)
    StyleCheckBoxEdge box, themeValue, partialState, pointerPart
    With box.TextFrame2.TextRange
        If fullState Then
            .Text = ChrW(10003)
            .Font.Size = boxSize * 0.62
        ElseIf partialState Then
            .Text = "-"
            .Font.Size = boxSize * 0.8
        Else
            .Text = vbNullString
        End If
        If partialState Then
            .Font.Fill.ForeColor.RGB = _
                IIf(mEnabled, themeValue.OnPrimaryColor, themeValue.OnMutedColor)
        End If
    End With
End Sub

' A checkbox face in one of three reads: full (accent fill and a check),
' partial (accent fill and a dash, the mixed state), or empty (surface
' fill and a border). full implies partial.
Private Sub StyleCheckBoxFace( _
    ByVal box As Shape, _
    ByVal boxSize As Double, _
    ByVal rowTop As Double, _
    ByVal rowPitch As Double, _
    ByVal themeValue As ReDimUI, _
    ByVal fullState As Boolean, _
    ByVal partialState As Boolean, _
    ByVal pointerPart As String _
)
    PlacePart box, mLeft, rowTop + (rowPitch - boxSize) / 2, boxSize, boxSize
    box.Fill.Visible = msoTrue
    StyleCheckBoxEdge box, themeValue, partialState, pointerPart
    If fullState Then
        StyleGlyphText box, ChrW(10003), _
            IIf(mEnabled, themeValue.OnPrimaryColor, themeValue.OnMutedColor), _
            boxSize * 0.62, themeValue
    ElseIf partialState Then
        StyleGlyphText box, "-", _
            IIf(mEnabled, themeValue.OnPrimaryColor, themeValue.OnMutedColor), _
            boxSize * 0.8, themeValue
    Else
        StyleGlyphText box, vbNullString, themeValue.OnSurfaceColor, _
            boxSize * 0.62, themeValue
    End If
    ShowPart box, BoolToMso(mVisible)
End Sub

' A check box's fill and edge: the accent when checked or mixed, tinted
' under the pointer and more while pressed, else the surface with a
' border, which takes the accent under the pointer. pointerPart is the
' part the pointer watch names the box by.
Private Sub StyleCheckBoxEdge( _
    ByVal box As Shape, _
    ByVal themeValue As ReDimUI, _
    ByVal filledState As Boolean, _
    ByVal pointerPart As String _
)
    If filledState And mEnabled Then
        box.Fill.ForeColor.RGB = PointerTint(ResolveFill(themeValue), _
            themeValue.OnPrimaryColor, pointerPart)
        box.Line.Visible = msoFalse
    Else
        box.Fill.ForeColor.RGB = themeValue.SurfaceColor
        box.Line.Visible = msoTrue
        box.Line.ForeColor.RGB = _
            IIf(PointerOn(pointerPart), themeValue.PrimaryColor, themeValue.BorderColor)
        box.Line.Weight = 1.25
    End If
End Sub

' Minus and plus squares around a bordered value face. The stepper's
' frame (its place and look) draws all three afresh when it changes;
' otherwise the face rewrites only its number, and each square only its
' fill under the pointer and its glyph's ink.
Private Sub ApplyStepper( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim minusInk As Long
    Dim plusInk As Long
    Dim faceWords As String

    If Not ExtrasCurrent(PartsState(themeValue)) Then
        ReDim mAppliedRowStates(1 To 3)
        PlacePart mainShape, mLeft + mHeight + 4, mTop, mWidth - 2 * (mHeight + 4), mHeight
        mainShape.Visible = BoolToMso(mVisible)
        PaintPart mainShape, themeValue.SurfaceColor, themeValue.BorderColor, 1
    End If
    faceWords = CStr(CLng(mValue))
    If LenB(mAppliedRowStates(1)) = 0 Then
        StyleGlyphText mainShape, faceWords, ResolveDrawnInk(themeValue), _
            IIf(mFontSize > 0, mFontSize, themeValue.BaseFontSize), themeValue
    ElseIf faceWords <> mAppliedRowStates(1) Then
        mainShape.TextFrame2.TextRange.Text = faceWords
    End If
    mAppliedRowStates(1) = faceWords
    ' A button with no step left in its direction reads muted, as a list
    ' pager with nothing beyond it does, the range narrowed to the value's
    ' side included.
    minusInk = ResolveDrawnInk(themeValue)
    plusInk = minusInk
    If mValue <= mSliderMin Then minusInk = themeValue.OnMutedColor
    If mValue >= mSliderMax Then plusInk = themeValue.OnMutedColor
    DrawStepButton hostSheet, themeValue, "minus", mLeft, "-", minusInk, mAppliedRowStates(2)
    DrawStepButton hostSheet, themeValue, "plus", mLeft + mWidth - mHeight, "+", plusInk, _
        mAppliedRowStates(3)
End Sub

' A stepper's minus or plus square: a muted fill, tinted under the
' pointer, and its glyph in the ink given. One drawn under this frame, and
' still there, rewrites only the fill or the ink that changed.
Private Sub DrawStepButton( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal partName As String, _
    ByVal partLeft As Double, _
    ByVal glyph As String, _
    ByVal glyphInk As Long, _
    ByRef appliedKey As String _
)
    Dim buttonShape As Shape
    Dim buttonFill As Long
    Dim buttonKey As String
    Dim priorLook() As String
    Dim partMade As Boolean

    buttonFill = PointerTint(themeValue.MutedColor, ResolveDrawnInk(themeValue), partName)
    buttonKey = CStr(buttonFill) & ":" & CStr(glyphInk)
    If buttonKey = appliedKey Then Exit Sub
    Set buttonShape = EnsurePartShape(hostSheet, partName, msoShapeRoundedRectangle, partMade)
    If LenB(appliedKey) > 0 And Not partMade Then
        priorLook = Split(appliedKey, ":")
        If priorLook(0) <> CStr(buttonFill) Then PaintPart buttonShape, buttonFill
        If priorLook(1) <> CStr(glyphInk) Then
            buttonShape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = glyphInk
        End If
    Else
        PlacePart buttonShape, partLeft, mTop, mHeight, mHeight
        PaintPart buttonShape, buttonFill
        StyleGlyphText buttonShape, glyph, glyphInk, themeValue.BaseFontSize + 2, themeValue
        ShowPart buttonShape, BoolToMso(mVisible)
    End If
    appliedKey = buttonKey
End Sub

Private Sub ApplyToggleKnob( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim knob As Shape
    Dim knobSize As Double
    Dim targetLeft As Double
    Dim glideBase As String
    Dim knobMade As Boolean

    If ExtrasCurrent(PartsState(themeValue) & ":" & CStr(mChecked)) Then Exit Sub
    Set knob = EnsurePartShape(hostSheet, "knob", msoShapeOval, knobMade)
    knobSize = mHeight - 4
    If knobSize < 4 Then knobSize = 4
    knob.Height = knobSize
    knob.Top = mTop + 2
    If mChecked Then
        targetLeft = mLeft + mWidth - knobSize - 2
    Else
        targetLeft = mLeft + 2
    End If
    ' A flip of a switch drawn in place already glides the knob across.
    glideBase = PartsState(themeValue)
    PlaceGliding knob, "knob", targetLeft, knobSize, _
        Not knobMade And mAppliedValid And mAppliedChecked <> mChecked _
        And glideBase = mAppliedGlideBase
    mAppliedGlideBase = glideBase
    knob.Fill.Visible = msoTrue
    ' On, the knob takes the ink that reads on the accent track, the way
    ' Windows draws it: white on the light theme's green, dark on the
    ' dark theme's, black on high contrast's yellow.
    If mChecked And mEnabled Then
        knob.Fill.ForeColor.RGB = themeValue.OnPrimaryColor
    Else
        knob.Fill.ForeColor.RGB = RGB(255, 255, 255)
    End If
    ShowPart knob, BoolToMso(mVisible)
End Sub

' A Toggle's Text: a caption right of the switch, sized to its words,
' that flips the switch when clicked, as a TickBox's caption does. It
' lies outside the control's width, which stays the switch's; a stack
' counts the room it takes (MeasureFlow), so a stack running across
' starts the next member past it.
Private Sub ApplyToggleCaption(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim captionShape As Shape
    Dim captionKey As String

    If LenB(mText) > 0 And mVisible Then
        captionKey = PartsState(themeValue) & ":" & mText & ":" & mAccessKey
    End If
    If captionKey = mAppliedToggleCaptionSig Then Exit Sub
    mAppliedToggleCaptionSig = captionKey
    If LenB(captionKey) = 0 Then
        DropPart hostSheet, "lbl"
        mToggleCaptionRoom = 0
        Exit Sub
    End If
    Set captionShape = EnsurePartShape(hostSheet, "lbl", msoShapeRectangle)
    captionShape.Left = mLeft + mWidth + 8
    captionShape.Top = mTop - 1
    captionShape.Height = mHeight + 2
    captionShape.Width = 600
    StyleCaptionPart captionShape, mText, themeValue
    If LenB(mAccessKey) > 0 Or LenB(mAppliedAccessKey) > 0 Then
        MarkAccessKey captionShape, mText
    End If
    captionShape.Width = captionShape.TextFrame2.TextRange.BoundWidth + 8
    mToggleCaptionRoom = 8 + captionShape.Width
    ShowPart captionShape, msoTrue
End Sub

' Puts a part at its target left and width, or, when it may glide and
' motion is on, leaves it where it is drawn and lets the frames close
' the distance. A part already gliding to this target keeps gliding; a
' new target takes it on from wherever it has got to.
Private Sub PlaceGliding( _
    ByVal partShape As Shape, _
    ByVal partName As String, _
    ByVal targetLeft As Double, _
    ByVal targetWidth As Double, _
    ByVal glides As Boolean _
)
    Dim leftGap As Double
    Dim widthGap As Double
    Dim alreadyGliding As Boolean

    alreadyGliding = (mGlidePart = partName)
    If alreadyGliding Then
        If Abs(mGlideTargetLeft - targetLeft) < 0.01 _
            And Abs(mGlideTargetWidth - targetWidth) < 0.01 Then Exit Sub
    End If
    If glides Or alreadyGliding Then
        If Not ReDimUI.MotionReduced Then
            leftGap = partShape.Left - targetLeft
            widthGap = partShape.Width - targetWidth
        End If
    End If
    If Abs(leftGap) < 0.75 And Abs(widthGap) < 0.75 Then
        partShape.Left = targetLeft
        partShape.Width = targetWidth
        If mGlidePart = partName Then mGlidePart = vbNullString
        Exit Sub
    End If
    ' A switch or tab strip ticks only while it glides.
    If Not alreadyGliding Then OwnerApp.TickablesChanged
    mGlidePart = partName
    mGlideTargetLeft = targetLeft
    mGlideTargetWidth = targetWidth
    mGlideGapLeft = leftGap
    mGlideGapWidth = widthGap
    ReDimUI.RequestPump
End Sub

' One frame of a glide: the distance shrinks by the time passed, the part
' moves, and under three quarters of a point it lands.
Private Sub TickGlide(ByVal hostSheet As Worksheet, ByVal elapsedMs As Long)
    Dim keepShare As Double
    Dim partName As String

    partName = mGlidePart
    keepShare = GLIDE_DECAY ^ (elapsedMs / 50#)
    mGlideGapLeft = mGlideGapLeft * keepShare
    mGlideGapWidth = mGlideGapWidth * keepShare
    If Abs(mGlideGapLeft) < 0.75 Then mGlideGapLeft = 0
    If Abs(mGlideGapWidth) < 0.75 Then mGlideGapWidth = 0
    ' Landed: cleared before the write, so a part gone missing cannot
    ' keep the frames coming, and the control leaves the ticking list.
    If mGlideGapLeft = 0 And mGlideGapWidth = 0 Then
        mGlidePart = vbNullString
        OwnerApp.TickablesChanged
    End If
    With hostSheet.Shapes(ShapeName & PART_SEPARATOR & partName)
        .Left = mGlideTargetLeft + mGlideGapLeft
        .Width = mGlideTargetWidth + mGlideGapWidth
    End With
End Sub

' A progress bar's value as the percent it shows, from 0 to 100; its
' alternative text reads the same, where it read "150 percent" over a
' full bar.
Private Function ProgressPercent() As Double
    ProgressPercent = mValue
    If ProgressPercent < 0 Then ProgressPercent = 0
    If ProgressPercent > 100 Then ProgressPercent = 100
End Function

Private Sub ApplyProgressFill( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim fillPart As Shape
    Dim clamped As Double

    Set fillPart = EnsurePartShape(hostSheet, "fill", msoShapeRectangle)
    clamped = ProgressPercent()
    fillPart.Left = mLeft
    fillPart.Top = mTop
    fillPart.Height = mHeight
    If clamped <= 0 Then
        fillPart.Visible = msoFalse
    Else
        fillPart.Width = mWidth * clamped / 100
        fillPart.Visible = BoolToMso(mVisible)
    End If
    fillPart.Fill.Visible = msoTrue
    ' A disabled or busy bar keeps its amount in the muted ink, as a
    ' slider's fill does: the muted fill matched the track and read empty.
    If mEnabled And Not mBusy Then
        fillPart.Fill.ForeColor.RGB = ResolveFill(themeValue)
    Else
        fillPart.Fill.ForeColor.RGB = themeValue.OnMutedColor
    End If
    ' A click on the fill runs the dispatcher, as on every ReDim shape,
    ' where it selected the fill for dragging.
    fillPart.OnAction = mAppliedOnAction
End Sub

' Dual listbox: the main shape is the left panel; the right panel, two
' counted headers, four move buttons, and the row shapes are parts. Rows
' render up to the panel capacity; the header count keeps overflow honest.
' The frame (both panels and the move buttons) is rewritten only when the
' layout changes; headers, rows, and paging arrows each keep the state
' they were last drawn with, so a row click rewrites that row alone.
Private Sub ApplyTransferParts( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim panelW As Double
    Dim panelH As Double
    Dim panelTop As Double
    Dim rightX As Double
    Dim btnX As Double
    Dim btnTop As Double
    Dim rightPanel As Shape
    Dim layoutKey As String
    Dim panelNo As Long

    EnsureTransferCollections
    For panelNo = 0 To 1
        PruneIndexSet mPanelSel(panelNo), ItemsOfPanel(panelNo).Count
        If mPanelOffset(panelNo) > PanelShownCount(panelNo) - TransferRowCapacity() Then
            mPanelOffset(panelNo) = PanelShownCount(panelNo) - TransferRowCapacity()
        End If
        If mPanelOffset(panelNo) < 0 Then mPanelOffset(panelNo) = 0
    Next panelNo
    TransferLayout panelW, panelTop, panelH, rightX, btnX, btnTop

    layoutKey = PartsState(themeValue)
    If Not (mAppliedValid And layoutKey = mAppliedTransferSig) Then
        mAppliedTransferSig = layoutKey
        PlacePart mainShape, mLeft, panelTop, panelW, panelH
        PaintPart mainShape, ResolveSurfaceFill(themeValue), themeValue.BorderColor, 1
        mainShape.Visible = BoolToMso(mVisible)

        Set rightPanel = EnsurePartShape(hostSheet, "rp", msoShapeRoundedRectangle)
        On Error Resume Next
        rightPanel.Adjustments(1) = 0.08
        On Error GoTo 0
        PlacePart rightPanel, rightX, panelTop, panelW, panelH
        PaintPart rightPanel, ResolveSurfaceFill(themeValue), themeValue.BorderColor, 1
        ShowPart rightPanel, BoolToMso(mVisible)

        ApplyTransferButton hostSheet, themeValue, "mvr", ">", _
            btnX, btnTop, TRANSFER_BUTTON_W, TRANSFER_BUTTON_H
        ApplyTransferButton hostSheet, themeValue, "mvar", ">>", _
            btnX, btnTop + (TRANSFER_BUTTON_H + TRANSFER_GAP), _
            TRANSFER_BUTTON_W, TRANSFER_BUTTON_H
        ApplyTransferButton hostSheet, themeValue, "mvl", "<", _
            btnX, btnTop + 2 * (TRANSFER_BUTTON_H + TRANSFER_GAP), _
            TRANSFER_BUTTON_W, TRANSFER_BUTTON_H
        ApplyTransferButton hostSheet, themeValue, "mval", "<<", _
            btnX, btnTop + 3 * (TRANSFER_BUTTON_H + TRANSFER_GAP), _
            TRANSFER_BUTTON_W, TRANSFER_BUTTON_H
        mAppliedPartTint = vbNullString
        mAppliedDropPanel = 0
        mAppliedMoveInkSig = vbNullString
    End If
    SyncMoveButtonInks hostSheet, themeValue
    SyncTransferDropTarget mainShape, hostSheet, themeValue

    ' The chosen panel's header ends short of its Reorderable arrows.
    ApplyTransferHeader hostSheet, themeValue, "hl", mLeft, panelW, TRANSFER_HEADER_H, _
        TransferHeaderText(0), panelW, mAppliedHeaderLeftSig
    ApplyTransferHeader hostSheet, themeValue, "hr", rightX, panelW, TRANSFER_HEADER_H, _
        TransferHeaderText(1), IIf(mReorderable, ReorderArrowLeft(rightX, panelW, 0) - rightX, _
        panelW), mAppliedHeaderRightSig
    SyncTransferRows hostSheet, themeValue, 0, mItems, "al", _
        mLeft, panelTop, panelW, panelH, mPanelSel(0), mPanelOffset(0), _
        mAppliedPanelRows(0), mAppliedLeftRowStates
    SyncTransferRows hostSheet, themeValue, 1, mChosenItems, "cl", _
        rightX, panelTop, panelW, panelH, mPanelSel(1), mPanelOffset(1), _
        mAppliedPanelRows(1), mAppliedRightRowStates
    ApplyTransferScroller hostSheet, themeValue, "alu", "ald", _
        mLeft, panelTop, panelW, panelH, PanelShownCount(0), mPanelOffset(0), _
        TransferRowCapacity(), mAppliedScrollLeftSig
    ApplyTransferScroller hostSheet, themeValue, "clu", "cld", _
        rightX, panelTop, panelW, panelH, PanelShownCount(1), mPanelOffset(1), _
        TransferRowCapacity(), mAppliedScrollRightSig
    SyncReorderButtons hostSheet, themeValue, rightX, panelW
    SyncTransferPartTint hostSheet, themeValue

    ' The keyboard cursor, while the list holds focus.
    Dim cursorItems As Long
    Dim cursorRow As Long
    Dim cursorWidth As Double
    If mKeyRow > TransferPanelCount(mKeyPanel) Then mKeyRow = TransferPanelCount(mKeyPanel)
    cursorItems = PanelShownCount(mKeyPanel)
    cursorRow = PanelShownPosition(mKeyPanel, mKeyRow)
    If cursorRow > 0 Then cursorRow = cursorRow - mPanelOffset(mKeyPanel)
    cursorWidth = panelW - 6
    If cursorItems > TransferRowCapacity() Then
        cursorWidth = cursorWidth - PAGER_TARGET - 2
    End If
    SyncKeyCursor hostSheet, themeValue, _
        ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId) And mVisible _
            And mKeyRow >= 1 And cursorRow >= 1 _
            And cursorRow <= TransferRowCapacity(), _
        IIf(mKeyPanel = 0, mLeft, rightX) + 3, _
        panelTop + 3 + (cursorRow - 1) * 20, cursorWidth, 20
End Sub

' A panel's counted header, rewritten only when its text or the layout
' changes.
Private Sub ApplyTransferHeader( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal partName As String, _
    ByVal headerLeft As Double, _
    ByVal headerWidth As Double, _
    ByVal headerHeight As Double, _
    ByVal headerText As String, _
    ByVal wordsRoom As Double, _
    ByRef appliedKey As String _
)
    Dim headerShape As Shape
    Dim headerKey As String

    headerKey = PartsState(themeValue) & ":" & CStr(wordsRoom) & ":" & headerText
    If headerKey = appliedKey Then Exit Sub
    appliedKey = headerKey
    Set headerShape = EnsurePartShape(hostSheet, partName, msoShapeRectangle)
    PlacePart headerShape, headerLeft, mTop - 1, headerWidth, headerHeight
    StyleCaptionPart headerShape, FittedCaption(headerText, wordsRoom, themeValue), themeValue
    ShowPart headerShape, BoolToMso(mVisible)
End Sub

' Small paging arrows on a panel's right edge, shown only when the list
' outgrows the rowCapacity rows the panel shows: a transfer panel's, or
' a long radio group's or check list's. appliedKey follows
' SyncListPager's convention: empty when absent, "?" when unknown after
' Render.
Private Sub ApplyTransferScroller( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal upPart As String, _
    ByVal downPart As String, _
    ByVal panelX As Double, _
    ByVal panelTop As Double, _
    ByVal panelW As Double, _
    ByVal panelH As Double, _
    ByVal itemTotal As Long, _
    ByVal panelOffset As Long, _
    ByVal rowCapacity As Long, _
    ByRef appliedKey As String _
)
    Dim scrollButton As Shape
    Dim scrollKey As String
    Dim firstDraw As Boolean
    Dim upInk As Long
    Dim downInk As Long

    If itemTotal > rowCapacity And mVisible Then
        ' An arrow with nothing beyond it reads muted, as a drop list's
        ' pager does at the first or last page.
        upInk = ResolveDrawnInk(themeValue)
        downInk = upInk
        If panelOffset <= 0 Then upInk = themeValue.OnMutedColor
        If panelOffset >= itemTotal - rowCapacity Then
            downInk = themeValue.OnMutedColor
        End If
        scrollKey = PartsState(themeValue) & ":" & CStr(panelX) & ":" & _
            CStr(panelTop) & ":" & CStr(panelW) & ":" & CStr(panelH) & ":" & _
            CStr(upInk) & ":" & CStr(downInk)
        If scrollKey = appliedKey Then Exit Sub
        firstDraw = (LenB(appliedKey) = 0 Or appliedKey = "?")
        appliedKey = scrollKey
        Set scrollButton = EnsurePartShape( _
            hostSheet, upPart, msoShapeRoundedRectangle)
        PlacePart scrollButton, panelX + panelW - PAGER_TARGET - 3, panelTop + 3, _
            PAGER_TARGET, PAGER_TARGET
        scrollButton.Fill.Visible = msoTrue
        scrollButton.Fill.ForeColor.RGB = themeValue.MutedColor
        StyleGlyphText scrollButton, ChrW(9650), upInk, 9, themeValue
        ShowPart scrollButton, msoTrue
        If firstDraw Then scrollButton.ZOrder msoBringToFront
        Set scrollButton = EnsurePartShape( _
            hostSheet, downPart, msoShapeRoundedRectangle)
        PlacePart scrollButton, panelX + panelW - PAGER_TARGET - 3, _
            panelTop + panelH - PAGER_TARGET - 3, PAGER_TARGET, PAGER_TARGET
        scrollButton.Fill.Visible = msoTrue
        scrollButton.Fill.ForeColor.RGB = themeValue.MutedColor
        StyleGlyphText scrollButton, ChrW(9660), downInk, 9, themeValue
        ShowPart scrollButton, msoTrue
        If firstDraw Then scrollButton.ZOrder msoBringToFront
    ElseIf LenB(appliedKey) > 0 Then
        appliedKey = vbNullString
        DropPart hostSheet, upPart
        DropPart hostSheet, downPart
    End If
End Sub

' The chosen panel's reorder arrows, square pointer targets at the right
' end of its header.
Private Sub SyncReorderButtons( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal rightX As Double, _
    ByVal panelW As Double _
)
    Dim reorderKey As String
    Dim arrowShape As Shape
    Dim partNo As Long

    If mReorderable And mVisible Then
        reorderKey = PartsState(themeValue) & ":" & CStr(rightX) & ":" & CStr(panelW)
    End If
    If reorderKey = mAppliedReorderSig Then Exit Sub
    mAppliedReorderSig = reorderKey
    If LenB(reorderKey) = 0 Then
        DropPart hostSheet, "mvu"
        DropPart hostSheet, "mvd"
        Exit Sub
    End If
    For partNo = 0 To 1
        Set arrowShape = EnsurePartShape(hostSheet, IIf(partNo = 0, "mvu", "mvd"), _
            msoShapeRoundedRectangle)
        arrowShape.Width = PAGER_TARGET
        arrowShape.Height = PAGER_TARGET
        arrowShape.Left = ReorderArrowLeft(rightX, panelW, partNo)
        arrowShape.Top = mTop - 1
        PaintPart arrowShape, themeValue.MutedColor
        StyleGlyphText arrowShape, IIf(partNo = 0, ChrW(9650), ChrW(9660)), _
            ResolveDrawnInk(themeValue), 9, themeValue
        ShowPart arrowShape, msoTrue
        arrowShape.ZOrder msoBringToFront
    Next partNo
    mAppliedPartTint = vbNullString
End Sub

' The left edge of the up (0) or down (1) reorder arrow.
Private Function ReorderArrowLeft( _
    ByVal rightX As Double, _
    ByVal panelW As Double, _
    ByVal partNo As Long _
) As Double
    ReorderArrowLeft = rightX + panelW - (2 - partNo) * (PAGER_TARGET + 2)
End Function

' Moves the chosen side's selected rows one place up or down among the
' rows the panel shows, a block at a time, stopping at the ends. With
' nothing selected the keys move the cursor's row. The cursor goes with
' its row.
Private Sub ReorderChosen( _
    ByVal hostApp As ReDimUI, _
    ByVal upward As Boolean, _
    ByVal cursorWithout As Boolean _
)
    Dim itemTotal As Long
    Dim texts() As String
    Dim marked() As Boolean
    Dim shownRows() As Long
    Dim shownTotal As Long
    Dim entry As Variant
    Dim idx As Long
    Dim upper As Long
    Dim lower As Long
    Dim cursorOnly As Boolean
    Dim moved As Boolean
    Dim rebuilt As Collection

    EnsureTransferCollections
    itemTotal = mChosenItems.Count
    If itemTotal < 2 Then Exit Sub
    ReDim texts(1 To itemTotal)
    ReDim marked(1 To itemTotal)
    For Each entry In mChosenItems
        idx = idx + 1
        texts(idx) = CStr(entry)
    Next entry
    For Each entry In mPanelSel(1)
        If CLng(entry) >= 1 And CLng(entry) <= itemTotal Then marked(CLng(entry)) = True
    Next entry
    ' With nothing selected, Alt+Up and Alt+Down move the cursor's row; the
    ' arrows move only a selection, where they moved the row last clicked.
    If mPanelSel(1).Count = 0 Then
        If Not cursorWithout Then Exit Sub
        If mKeyPanel <> 1 Or mKeyRow < 1 Or mKeyRow > itemTotal Then Exit Sub
        marked(mKeyRow) = True
        cursorOnly = True
    End If
    shownTotal = PanelShownRows(1, shownRows)
    If shownTotal < 2 Then Exit Sub
    If upward Then
        For idx = 2 To shownTotal
            upper = shownRows(idx - 1)
            lower = shownRows(idx)
            If marked(lower) And Not marked(upper) Then
                SwapChosenRows texts, marked, upper, lower
                moved = True
            End If
        Next idx
    Else
        For idx = shownTotal - 1 To 1 Step -1
            upper = shownRows(idx)
            lower = shownRows(idx + 1)
            If marked(upper) And Not marked(lower) Then
                SwapChosenRows texts, marked, upper, lower
                moved = True
            End If
        Next idx
    End If
    If Not moved Then Exit Sub
    Set rebuilt = New Collection
    For idx = 1 To itemTotal
        rebuilt.Add texts(idx)
    Next idx
    ' A new list of the same length at an address the old one freed would
    ' pass for it in the filter cache, so the item version moves.
    Set mChosenItems = rebuilt
    ItemsChanged
    Set mPanelSel(1) = New Collection
    For idx = 1 To itemTotal
        If marked(idx) And Not cursorOnly Then mPanelSel(1).Add idx
    Next idx
    Touch
    CommitTransferChange hostApp
End Sub

' Two chosen rows trade places, marks and the key cursor with them.
Private Sub SwapChosenRows( _
    ByRef texts() As String, _
    ByRef marked() As Boolean, _
    ByVal upper As Long, _
    ByVal lower As Long _
)
    Dim heldText As String
    Dim heldMark As Boolean

    heldText = texts(upper)
    texts(upper) = texts(lower)
    texts(lower) = heldText
    heldMark = marked(upper)
    marked(upper) = marked(lower)
    marked(lower) = heldMark
    If mKeyPanel = 1 Then
        If mKeyRow = upper Then
            mKeyRow = lower
        ElseIf mKeyRow = lower Then
            mKeyRow = upper
        End If
    End If
End Sub

' The item numbers a transfer panel shows, in order, into shownItems;
' returns how many.
Private Function PanelShownRows(ByVal panelIndex As Long, ByRef shownItems() As Long) As Long
    Dim shownTotal As Long
    Dim idx As Long

    shownTotal = PanelShownCount(panelIndex)
    If shownTotal = 0 Then Exit Function
    ReDim shownItems(1 To shownTotal)
    For idx = 1 To shownTotal
        shownItems(idx) = PanelShownItem(panelIndex, idx)
    Next idx
    PanelShownRows = shownTotal
End Function

Private Function PanelFilter(ByVal panelIndex As Long) As String
    PanelFilter = mPanelFilter(panelIndex)
End Function

' How many rows a transfer panel shows: all its items, or with a filter
' those whose text holds it.
Private Function PanelShownCount(ByVal panelIndex As Long) As Long
    If LenB(PanelFilter(panelIndex)) = 0 Then
        PanelShownCount = TransferPanelCount(panelIndex)
        Exit Function
    End If
    EnsureShownRows panelIndex
    PanelShownCount = mShownCount(panelIndex)
End Function

' The item number at a shown position, 0 past the end.
Private Function PanelShownItem(ByVal panelIndex As Long, ByVal shownPosition As Long) As Long
    If shownPosition < 1 Then Exit Function
    If LenB(PanelFilter(panelIndex)) = 0 Then
        If shownPosition <= TransferPanelCount(panelIndex) Then
            PanelShownItem = shownPosition
        End If
        Exit Function
    End If
    EnsureShownRows panelIndex
    If shownPosition > mShownCount(panelIndex) Then Exit Function
    ' The two shown lists stay apart: VBA hands arrays around by copy.
    If panelIndex = 0 Then
        PanelShownItem = mShownLeft(shownPosition)
    Else
        PanelShownItem = mShownRight(shownPosition)
    End If
End Function

' The shown position of an item, 0 when the filter hides it.
Private Function PanelShownPosition(ByVal panelIndex As Long, ByVal itemIndex As Long) As Long
    Dim shownTotal As Long
    Dim idx As Long

    If itemIndex < 1 Then Exit Function
    If LenB(PanelFilter(panelIndex)) = 0 Then
        If itemIndex <= TransferPanelCount(panelIndex) Then
            PanelShownPosition = itemIndex
        End If
        Exit Function
    End If
    shownTotal = PanelShownCount(panelIndex)
    For idx = 1 To shownTotal
        If PanelShownItem(panelIndex, idx) = itemIndex Then
            PanelShownPosition = idx
            Exit Function
        End If
    Next idx
End Function

' A filtered panel's item numbers, read once per filter, item version,
' and item list.
Private Sub EnsureShownRows(ByVal panelIndex As Long)
    Dim panelItems As Collection
    Dim cacheKey As String
    Dim filterText As String
    Dim shownItems() As Long
    Dim shownTotal As Long
    Dim entry As Variant
    Dim idx As Long

    EnsureTransferCollections
    Set panelItems = ItemsOfPanel(panelIndex)
    filterText = PanelFilter(panelIndex)
    cacheKey = filterText & Chr$(1) & CStr(mItemsVersion) & ":" & _
        CStr(ObjPtr(panelItems)) & ":" & CStr(panelItems.Count)
    If cacheKey = mShownKey(panelIndex) Then Exit Sub
    ReDim shownItems(0 To panelItems.Count)
    For Each entry In panelItems
        idx = idx + 1
        If InStr(1, CStr(entry), filterText, vbTextCompare) > 0 Then
            shownTotal = shownTotal + 1
            shownItems(shownTotal) = idx
        End If
    Next entry
    If panelIndex = 0 Then
        mShownLeft = shownItems
    Else
        mShownRight = shownItems
    End If
    mShownCount(panelIndex) = shownTotal
    mShownKey(panelIndex) = cacheKey
End Sub

' A panel's header: its caption and count, and with a filter the
' filter in quotes and how many of the items show.
Private Function TransferHeaderText(ByVal panelIndex As Long) As String
    Dim captionText As String

    captionText = mPanelCaption(panelIndex)
    If LenB(captionText) = 0 Then
        captionText = Phrase(IIf(panelIndex = 0, UI_AVAILABLE, UI_SELECTED))
    End If
    If LenB(PanelFilter(panelIndex)) = 0 Then
        TransferHeaderText = captionText & " (" & TransferPanelCount(panelIndex) & ")"
    Else
        TransferHeaderText = Phrase(UI_PANEL_FILTERED, captionText, PanelFilter(panelIndex), _
            PanelShownCount(panelIndex), TransferPanelCount(panelIndex))
    End If
End Function

' Typing while a transfer or check list has the keys builds a filter:
' a character adds to it, Backspace takes one off. True when the key
' was the filter's. The transfer list filters the panel its cursor is
' in, and the cursor moves to the first row left showing.
Private Function TypeListFilter(ByVal keyText As String) As Boolean
    Dim filterText As String

    keyText = TypedKeyChar(keyText)
    ' A check list is one panel, 0, where its cursor always is.
    filterText = PanelFilter(mKeyPanel)
    If keyText = "{BS}" Then
        If LenB(filterText) = 0 Then Exit Function
        filterText = Left$(filterText, Len(filterText) - 1)
    ElseIf Len(keyText) = 1 And keyText <> " " Then
        filterText = filterText & keyText
    Else
        Exit Function
    End If
    SetListFilter filterText
    TypeListFilter = True
End Function

' Sets the filter of the transfer panel the cursor is in, or of the
' check list, and rewinds to its first row.
Private Sub SetListFilter(ByVal filterText As String)
    mPanelFilter(mKeyPanel) = filterText
    ' The window goes back to the top, so the first row left showing is
    ' in view: a transfer panel's window, or the check list's.
    If mKind = KIND_TRANSFER Then
        mPanelOffset(mKeyPanel) = 0
    Else
        mListOffset = 0
    End If
    PlaceKeyCursor mKeyPanel, PanelShownItem(mKeyPanel, 1)
    Touch
End Sub

' Esc on a filtered list clears the filter first. True when it did.
Private Function ClearListFilter() As Boolean
    If mKind = KIND_TRANSFER Or mKind = KIND_CHECKLIST Then
        If LenB(PanelFilter(mKeyPanel)) = 0 Then
            ' The panel the cursor left may keep its filter: Esc clears
            ' that one before focus leaves, where it left the list with
            ' rows hidden that >> then passed over.
            If mKind <> KIND_TRANSFER Then Exit Function
            If LenB(PanelFilter(1 - mKeyPanel)) = 0 Then Exit Function
            mPanelFilter(1 - mKeyPanel) = vbNullString
            mPanelOffset(1 - mKeyPanel) = 0
            Touch
            ClearListFilter = True
            Exit Function
        End If
    ElseIf mKind = KIND_TABLE Then
        If LenB(mTableFilter) = 0 Then Exit Function
        SetTableFilter vbNullString
        ClearListFilter = True
        Exit Function
    ElseIf mKind = KIND_SELECT Then
        If LenB(mSelectFilter) = 0 Or Not mSelectOpen Then Exit Function
        SetSelectFilter vbNullString
        ClearListFilter = True
        Exit Function
    Else
        Exit Function
    End If
    SetListFilter vbNullString
    ClearListFilter = True
End Function

' The move button or paging arrow under the pointer takes the pointer
' tint; the one that had it goes back to its plain fill.
Private Sub SyncTransferPartTint(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim tintKey As String
    Dim priorPart As String

    Select Case mHoveredPart
        Case "mvr", "mvar", "mvl", "mval", "alu", "ald", "clu", "cld", _
            "mvu", "mvd"
            If PointerOn(mHoveredPart) Then tintKey = PointerKey()
    End Select
    If tintKey = mAppliedPartTint Then Exit Sub
    On Error Resume Next
    If LenB(mAppliedPartTint) > 0 Then
        priorPart = Left$(mAppliedPartTint, Len(mAppliedPartTint) - 1)
        hostSheet.Shapes(ShapeName & PART_SEPARATOR & priorPart) _
            .Fill.ForeColor.RGB = themeValue.MutedColor
    End If
    If LenB(tintKey) > 0 Then
        hostSheet.Shapes(ShapeName & PART_SEPARATOR & mHoveredPart) _
            .Fill.ForeColor.RGB = PointerTint(themeValue.MutedColor, _
                ResolveDrawnInk(themeValue), mHoveredPart)
    End If
    On Error GoTo 0
    mAppliedPartTint = tintKey
End Sub

' A move button with nothing to move reads muted, as a pager with
' nothing beyond it does: > and < while their panel shows no selected
' row, >> and << while their panel shows no rows.
Private Sub SyncMoveButtonInks(ByVal hostSheet As Worksheet, ByVal themeValue As ReDimUI)
    Dim canMove(1 To 4) As Boolean
    Dim partNames As Variant
    Dim inkKey As String
    Dim idx As Long

    EnsureTransferCollections
    canMove(1) = ShowsSelection(0)
    canMove(2) = PanelShownCount(0) > 0
    canMove(3) = ShowsSelection(1)
    canMove(4) = PanelShownCount(1) > 0
    inkKey = CStr(themeValue.ThemeRevision) & ":" & CStr(mEnabled)
    For idx = 1 To 4
        inkKey = inkKey & IIf(canMove(idx), "1", "0")
    Next idx
    If inkKey = mAppliedMoveInkSig Then Exit Sub
    mAppliedMoveInkSig = inkKey
    partNames = Array("mvr", "mvar", "mvl", "mval")
    On Error Resume Next
    For idx = 1 To 4
        hostSheet.Shapes(ShapeName & PART_SEPARATOR & partNames(idx - 1)) _
            .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = _
            IIf(canMove(idx), ResolveDrawnInk(themeValue), themeValue.OnMutedColor)
    Next idx
    On Error GoTo 0
End Sub

' Whether a panel's filter shows any of its selected rows, the rows > and
' < move; one pass over the rows shown and one over the selection.
Private Function ShowsSelection(ByVal panelIndex As Long) As Boolean
    Dim shownFlags() As Boolean
    Dim shownPos As Long
    Dim entry As Variant

    If mPanelSel(panelIndex).Count = 0 Then Exit Function
    If LenB(PanelFilter(panelIndex)) = 0 Then
        ShowsSelection = True
        Exit Function
    End If
    If PanelShownCount(panelIndex) = 0 Then Exit Function
    ReDim shownFlags(0 To TransferPanelCount(panelIndex))
    For shownPos = 1 To PanelShownCount(panelIndex)
        shownFlags(PanelShownItem(panelIndex, shownPos)) = True
    Next shownPos
    For Each entry In mPanelSel(panelIndex)
        If CLng(entry) >= 1 And CLng(entry) <= UBound(shownFlags) Then
            If shownFlags(CLng(entry)) Then
                ShowsSelection = True
                Exit Function
            End If
        End If
    Next entry
End Function

Private Sub ApplyTransferButton( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal partName As String, _
    ByVal glyph As String, _
    ByVal buttonLeft As Double, _
    ByVal buttonTop As Double, _
    ByVal buttonWidth As Double, _
    ByVal buttonHeight As Double _
)
    Dim moveButton As Shape

    Set moveButton = EnsurePartShape( _
        hostSheet, partName, msoShapeRoundedRectangle)
    On Error Resume Next
    moveButton.Adjustments(1) = 0.25
    On Error GoTo 0
    PlacePart moveButton, buttonLeft, buttonTop, buttonWidth, buttonHeight
    moveButton.Fill.Visible = msoTrue
    moveButton.Fill.ForeColor.RGB = themeValue.MutedColor
    StyleGlyphText moveButton, glyph, ResolveDrawnInk(themeValue), _
        themeValue.BaseFontSize, themeValue
    ShowPart moveButton, BoolToMso(mVisible)
End Sub

' One panel's window of rows. Each row keeps the state it was last drawn
' with, so selecting a row or paging rewrites only rows that changed; a
' row whose frame held rewrites only its fill, text, and ink, and a row
' is brought to the front only when first drawn.
Private Sub SyncTransferRows( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal panelIndex As Long, _
    ByVal itemsRef As Collection, _
    ByVal partPrefix As String, _
    ByVal panelX As Double, _
    ByVal panelTop As Double, _
    ByVal panelW As Double, _
    ByVal panelH As Double, _
    ByVal selectionSet As Collection, _
    ByVal scrollOffset As Long, _
    ByRef appliedRows As Long, _
    ByRef rowStates() As String _
)
    Dim rowShape As Shape
    Dim idx As Long
    Dim wanted As Long
    Dim itemIndex As Long
    Dim rowWidth As Double
    Dim resolvedSize As Double
    Dim rowSelected As Boolean
    Dim rowKey As String
    Dim priorKey As String
    Dim rowText As String
    Dim rowFill As Long
    Dim rowInk As Long
    Dim partCreated As Boolean
    Dim layoutKey As String
    Dim shownTotal As Long

    shownTotal = PanelShownCount(panelIndex)
    wanted = shownTotal - scrollOffset
    If wanted > Int((panelH - 6) / TRANSFER_ROW_H) Then
        wanted = Int((panelH - 6) / TRANSFER_ROW_H)
    End If
    If wanted < 0 Then wanted = 0
    If Not mVisible Then wanted = 0
    rowWidth = panelW - 6
    If shownTotal > Int((panelH - 6) / TRANSFER_ROW_H) Then
        ' Leave room for the paging arrows.
        rowWidth = rowWidth - PAGER_TARGET - 2
    End If
    resolvedSize = mFontSize
    If resolvedSize <= 0 Then resolvedSize = themeValue.BaseFontSize
    layoutKey = PartsState(themeValue) & ":" & CStr(panelX) & ":" & _
        CStr(panelTop) & ":" & CStr(rowWidth)
    EnsureRowStates rowStates, wanted
    For idx = 1 To wanted
        itemIndex = PanelShownItem(panelIndex, scrollOffset + idx)
        rowSelected = IndexSetHas(selectionSet, itemIndex)
        If rowSelected Then
            rowFill = themeValue.PrimaryColor
            rowInk = themeValue.OnPrimaryColor
        Else
            rowFill = ResolveSurfaceFill(themeValue)
            rowInk = themeValue.OnSurfaceColor
        End If
        rowFill = PointerTint(rowFill, rowInk, partPrefix & idx)
        ' Past its insets and the gutter, a long item ends in an ellipsis
        ' instead of running into the move buttons and the other panel.
        rowText = GutterText(rowSelected, _
            FitWordsToWidth(OneLineWords(CStr(itemsRef.Item(itemIndex))), _
            rowWidth - 10 - LIST_GUTTER, themeValue.FontName, resolvedSize, False))
        rowKey = layoutKey & Chr$(1) & CStr(rowFill) & ":" & _
            CStr(rowInk) & ":" & rowText
        priorKey = rowStates(idx)
        If rowKey <> priorKey Then
            rowStates(idx) = rowKey
            Set rowShape = EnsurePartShape( _
                hostSheet, partPrefix & idx, msoShapeRoundedRectangle, partCreated)
            If KeyFrame(priorKey) = layoutKey And Not partCreated Then
                ' Same frame: only the fill, the text, and the ink move.
                rowShape.Fill.ForeColor.RGB = rowFill
                With rowShape.TextFrame2.TextRange
                    .Text = rowText
                    .Font.Fill.ForeColor.RGB = rowInk
                End With
            Else
                ' The hover and selection fills round their corners inside
                ' the rounded panel.
                RoundCorners rowShape, TRANSFER_ROW_H
                PlacePart rowShape, panelX + 3, panelTop + 3 + (idx - 1) * TRANSFER_ROW_H, _
                    rowWidth, TRANSFER_ROW_H
                rowShape.Fill.Visible = msoTrue
                rowShape.Fill.ForeColor.RGB = rowFill
                StyleTextPart rowShape, rowText, msoAlignLeft, resolvedSize, False, rowInk, _
                    themeValue, leftInset:=6, rightInset:=4, yInset:=1
                If LenB(priorKey) = 0 Or partCreated Then
                    EnsureGutterTab rowShape
                End If
                ShowPart rowShape, msoTrue
                If LenB(priorKey) = 0 Then rowShape.ZOrder msoBringToFront
            End If
        End If
    Next idx
    EnsureRowStates rowStates, appliedRows
    For idx = wanted + 1 To appliedRows
        rowStates(idx) = vbNullString
        DropPart hostSheet, partPrefix & idx
    Next idx
    appliedRows = wanted
End Sub

Private Sub ApplySelectParts( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    ApplyListCaret hostSheet, themeValue, 14
    SyncDropList hostSheet, themeValue
End Sub

' The drop-down caret at the face's right edge, shared by the SelectBox
' and the ComboBox.
Private Sub ApplyListCaret( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal rightInset As Double _
)
    Dim caret As Shape

    If ExtrasCurrent(PartsState(themeValue) & ":" & CStr(mStyleVariant)) Then Exit Sub
    Set caret = EnsurePartShape(hostSheet, "caret", msoShapeIsoscelesTriangle)
    caret.Width = 8
    caret.Height = 5
    caret.Left = mLeft + mWidth - rightInset
    caret.Top = mTop + (mHeight - 5) / 2
    caret.Rotation = 180
    caret.Fill.Visible = msoTrue
    If mIsMenu Then
        caret.Fill.ForeColor.RGB = ResolveTextColor(themeValue)
    Else
        caret.Fill.ForeColor.RGB = themeValue.OnMutedColor
    End If
    ShowPart caret, BoolToMso(mVisible)
End Sub

' Slim centered track, accent fill up to the value, and a round thumb. The
' slider's frame (its place and look) draws its parts afresh when it
' changes; otherwise a new value moves the fill's end, the thumb, and the
' bubble, and the pointer or a drag restyles only the thumb's fill. The
' fill, thumb, and bubble keep their keys in the row states, 1 to 3.
Private Sub ApplySlideBar( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim fillPart As Shape
    Dim thumb As Shape
    Dim trackTop As Double
    Dim fraction As Double
    Dim thumbSize As Double
    Dim thumbLeft As Double
    Dim thumbFill As Long
    Dim partKey As String
    Dim partMade As Boolean
    Dim priorLook() As String

    trackTop = mTop + (mHeight - 6) / 2
    If Not ExtrasCurrent(PartsState(themeValue)) Then
        ReDim mAppliedRowStates(1 To 3)
        PlacePart mainShape, mLeft, trackTop, mWidth, 6
        mainShape.Visible = BoolToMso(mVisible)
        PaintPart mainShape, themeValue.MutedColor
    End If
    fraction = SlideFraction()

    partKey = CStr(fraction)
    If partKey <> mAppliedRowStates(1) Then
        Set fillPart = EnsurePartShape(hostSheet, "fill", msoShapeRoundedRectangle, partMade)
        If LenB(mAppliedRowStates(1)) = 0 Or partMade Then
            fillPart.Left = mLeft
            fillPart.Top = trackTop
            fillPart.Height = 6
            If mEnabled Then
                PaintPart fillPart, ResolveFill(themeValue)
            Else
                PaintPart fillPart, themeValue.OnMutedColor
            End If
            fillPart.OnAction = mAppliedOnAction
        End If
        If fraction <= 0 Then
            fillPart.Visible = msoFalse
        Else
            fillPart.Width = mWidth * fraction
            fillPart.Visible = BoolToMso(mVisible)
        End If
        mAppliedRowStates(1) = partKey
    End If

    thumbSize = mHeight
    thumbLeft = mLeft + mWidth * fraction - thumbSize / 2
    ' The engaged thumb carries the accent so tracking mode is visible.
    If mSlideTracking Then
        thumbFill = ResolveFill(themeValue)
    Else
        thumbFill = PointerTint(RGB(255, 255, 255), themeValue.OnSurfaceColor)
    End If
    partKey = CStr(thumbLeft) & ":" & CStr(thumbFill)
    If partKey <> mAppliedRowStates(2) Then
        Set thumb = EnsurePartShape(hostSheet, "thumb", msoShapeOval, partMade)
        If LenB(mAppliedRowStates(2)) = 0 Or partMade Then
            PlacePart thumb, thumbLeft, mTop, thumbSize, thumbSize
            PaintPart thumb, thumbFill, themeValue.BorderColor, 1.25
            ShowPart thumb, BoolToMso(mVisible)
        Else
            priorLook = Split(mAppliedRowStates(2), ":")
            If priorLook(0) <> CStr(thumbLeft) Then thumb.Left = thumbLeft
            If priorLook(1) <> CStr(thumbFill) Then thumb.Fill.ForeColor.RGB = thumbFill
        End If
        mAppliedRowStates(2) = partKey
    End If
    SyncSlideBubble hostSheet, themeValue, mVisible And (mSlideTracking Or _
        ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId)), thumbLeft + thumbSize / 2
End Sub

' The value in a bubble over the thumb while a drag or keyboard focus
' moves it; below the track when there is no room above. One drawn under
' this frame rewrites its words and width when the value changes, and its
' place when the thumb moves.
Private Sub SyncSlideBubble( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal bubbleOn As Boolean, _
    ByVal centerX As Double _
)
    Dim bubble As Shape
    Dim bubbleText As String
    Dim bubbleSize As Double
    Dim bubbleWidth As Double
    Dim bubbleKey As String
    Dim priorKey As String
    Dim partMade As Boolean

    If Not bubbleOn Then
        If mAppliedBubble Then
            mAppliedBubble = False
            mAppliedRowStates(3) = vbNullString
            DropPart hostSheet, "vb"
        End If
        Exit Sub
    End If
    bubbleText = CStr(mValue)
    bubbleKey = bubbleText & ":" & CStr(centerX)
    priorKey = mAppliedRowStates(3)
    If bubbleKey = priorKey Then Exit Sub
    mAppliedRowStates(3) = bubbleKey
    bubbleSize = mFontSize
    If bubbleSize <= 0 Then bubbleSize = themeValue.BaseFontSize
    bubbleSize = bubbleSize - 1
    bubbleWidth = WordsWidth(bubbleText, themeValue.FontName, bubbleSize, True) + 12
    If bubbleWidth < 24 Then bubbleWidth = 24
    Set bubble = EnsurePartShape(hostSheet, "vb", msoShapeRoundedRectangle, partMade)
    mAppliedBubble = True
    If LenB(priorKey) > 0 And Not partMade Then
        If Left$(priorKey, InStrRev(priorKey, ":") - 1) <> bubbleText Then
            bubble.TextFrame2.TextRange.Text = bubbleText
            bubble.Width = bubbleWidth
        End If
        bubble.Left = centerX - bubbleWidth / 2
        Exit Sub
    End If
    bubble.Width = bubbleWidth
    bubble.Height = bubbleSize + 8
    bubble.Left = centerX - bubbleWidth / 2
    If mTop - bubbleSize - 12 >= 0 Then
        bubble.Top = mTop - bubbleSize - 12
    Else
        bubble.Top = mTop + mHeight + 4
    End If
    PaintPart bubble, themeValue.PrimaryColor
    StyleTextPart bubble, bubbleText, msoAlignCenter, bubbleSize, True, _
        themeValue.OnPrimaryColor, themeValue, leftInset:=2, rightInset:=2
    ShowPart bubble, msoTrue
End Sub

Private Function SlideFraction() As Double
    SlideFraction = (mValue - mSliderMin) / (mSliderMax - mSliderMin)
    If SlideFraction < 0 Then SlideFraction = 0
    If SlideFraction > 1 Then SlideFraction = 1
End Function

' Applies a track fraction to the value with SliderRange snapping. The drag
' loop calls it live; tests call it directly as a deterministic seam.
Friend Sub SlideToFraction( _
    ByVal hostApp As ReDimUI, _
    ByVal fraction As Double, _
    ByVal fireChange As Boolean _
)
    Dim rawValue As Double
    Dim snapped As Double

    If fraction < 0 Then fraction = 0
    If fraction > 1 Then fraction = 1
    rawValue = mSliderMin + fraction * (mSliderMax - mSliderMin)
    ' The nearest step, halves rounding up, or the far end itself when it
    ' is nearer: a step that does not divide the range stopped End and a
    ' drag to the end short of the maximum, and CLng's rounding to even
    ' stopped some ranges a step shorter still.
    snapped = mSliderMin + Int((rawValue - mSliderMin) / mSliderStep + 0.5) * mSliderStep
    If snapped > mSliderMax Or mSliderMax - rawValue < Abs(rawValue - snapped) Then
        snapped = mSliderMax
    End If
    ' A value that snaps back to where it was is no change: a click on
    ' the thumb, or a typed digit between steps, fires nothing.
    If snapped = mValue Then Exit Sub
    mValue = snapped
    If LenB(mWritesToKey) > 0 Then WriteOwnKey hostApp, mValue
    Touch
    If fireChange Then RunChangeHandler hostApp
End Sub

' Click-to-set: one cursor read at dispatch time, snapped and applied.
' Deliberately loop-free; nothing in ReDim may block the pump, and shape
' OnAction fires on mouse up anyway, so there is no held button to track.
Friend Sub HandleSlideClick(ByVal hostApp As ReDimUI)
    Dim fraction As Double

    fraction = CursorTrackFraction()
    If fraction < 0 Then Exit Sub
    SlideToFraction hostApp, fraction, True
End Sub

' True press-drag, watched by the pump: OnAction only fires at mouse up,
' so the frames themselves detect the left-button press edge, hit-test the
' cursor against this slider's rectangle, and run the drag session - value
' tracks while the button is held, finalizes on release. One key-state
' poll and at most one cursor read per frame; nothing blocks.
' The press watch each frame: a slider's drag, a transfer list's row
' drag.
Friend Sub TickPressDrag(ByVal hostApp As ReDimUI, ByVal buttonDown As Boolean)
    Dim fraction As Double

    If mKind = KIND_TRANSFER Then
        TickTransferDrag hostApp, buttonDown
        Exit Sub
    End If
    If mKind <> KIND_SLIDEBAR Then Exit Sub
    If mSlideTracking Then
        If Not mVisible Or Not mEnabled Or mBusy Then
            EndSlideDrag
        ElseIf buttonDown Then
            fraction = CursorTrackFraction()
            If fraction >= 0 Then ContinueSlideDrag hostApp, fraction
        Else
            EndSlideDrag
        End If
    ElseIf buttonDown And Not mSlidePrevButtonDown Then
        ' Sheet points on a sheet behind the active one are not under
        ' the pointer, whatever their numbers. A busy slider takes no
        ' press, as a busy control takes no click.
        If mVisible And mEnabled And Not mBusy And SheetInFront(hostApp) Then
            ' Floating chrome paints above the track: a press that lands
            ' on an open drop list or a modal overlay belongs to the
            ' chrome, and the geometric track test must not reach
            ' through it.
            If Not PressClaimedByChrome(hostApp) Then
                If CursorOverTrack() Then
                    fraction = CursorTrackFraction()
                    If fraction >= 0 Then BeginSlideDrag hostApp, fraction
                End If
            End If
        End If
    End If
    mSlidePrevButtonDown = buttonDown
End Sub

Private Function SheetInFront(ByVal hostApp As ReDimUI) As Boolean
    On Error Resume Next
    SheetInFront = (hostApp.Sheet Is ActiveSheet)
    On Error GoTo 0
End Function

Private Function PressClaimedByChrome(ByVal hostApp As ReDimUI) As Boolean
    Dim pointsX As Double
    Dim pointsY As Double

    If Not PointerPoints(pointsX, pointsY) Then Exit Function
    PressClaimedByChrome = hostApp.PointClaimedByChrome( _
        pointsX, pointsY, mComponentId)
End Function

' The pointer in sheet points: the test override when one is set, else
' the cursor mapped through the active window. False when unmappable.
Private Function PointerPoints( _
    ByRef pointsX As Double, _
    ByRef pointsY As Double _
) As Boolean
    Dim screenPoint As RdxScreenPoint

    If ReDimUI.PointerOverride(pointsX, pointsY) Then
        PointerPoints = True
        Exit Function
    End If
    If GetCursorPos(screenPoint) = 0 Then Exit Function
    pointsX = ScreenToSheetPoints(screenPoint.pixelX, False)
    If pointsX = UNMAPPABLE_POINTS Then Exit Function
    pointsY = ScreenToSheetPoints(screenPoint.pixelY, True)
    If pointsY = UNMAPPABLE_POINTS Then Exit Function
    PointerPoints = True
End Function

' True when a sheet point lies on the face or on the open list's rows and
' pagers, below the face or above it, with a two-point slop.
Private Function ListAreaHolds( _
    ByVal pointsX As Double, _
    ByVal pointsY As Double _
) As Boolean
    If mKind = KIND_DATE Then
        ListAreaHolds = (pointsX >= mLeft - 2 And pointsX <= mLeft + mWidth + 2 _
            And pointsY >= mTop - 2 And pointsY <= mTop + mHeight + 2) _
            Or (pointsX >= mLeft - 2 And pointsX <= mLeft + CAL_WIDTH + 2 _
            And pointsY >= CalendarTop() - 2 _
            And pointsY <= CalendarTop() + CAL_DEPTH + 2)
        Exit Function
    End If
    ' The face, then the rows and pagers across the span they drew.
    If pointsX >= mLeft - 2 And pointsX <= mLeft + mWidth + 2 _
        And pointsY >= mTop - 2 And pointsY <= mTop + mHeight + 2 Then
        ListAreaHolds = True
        Exit Function
    End If
    If pointsX < ListSpanLeft() - 2 Then Exit Function
    If pointsX > ListSpanLeft() + ListSpanWidth() + 2 Then Exit Function
    If pointsY < ListTop() - 2 Then Exit Function
    If pointsY > ListTop() + DropListDepth() + 2 Then Exit Function
    ListAreaHolds = True
End Function

' True when this component projects floating chrome over the given
' sheet point: a visible modal overlay claims everything it covers, an
' open drop list claims its face plus the dropped rows and pagers.
Friend Function ChromeClaimsPoint( _
    ByVal pointsX As Double, _
    ByVal pointsY As Double _
) As Boolean
    If Not mVisible Then Exit Function
    If mKind = KIND_OVERLAY Then
        If pointsX >= mLeft And pointsX <= mLeft + mWidth _
            And pointsY >= mTop And pointsY <= mTop + mHeight Then
            ChromeClaimsPoint = True
        End If
        Exit Function
    End If
    If (mKind = KIND_COMBO Or mKind = KIND_SELECT Or mKind = KIND_DATE) _
        And mSelectOpen Then
        ChromeClaimsPoint = ListAreaHolds(pointsX, pointsY)
    End If
End Function

' True when this control's open drop list holds the point: its face or
' its rows and pagers.
Friend Function ListHoldsPoint(ByVal pointsX As Double, ByVal pointsY As Double) As Boolean
    If Not mVisible Then Exit Function
    If (mKind = KIND_COMBO Or mKind = KIND_SELECT Or mKind = KIND_DATE) _
        And mSelectOpen Then
        ListHoldsPoint = ListAreaHolds(pointsX, pointsY)
    End If
End Function

' True when this visible control's rectangle holds the point.
Friend Function CoversPoint(ByVal pointsX As Double, ByVal pointsY As Double) As Boolean
    If Not mVisible Or mKind = KIND_STACK Then Exit Function
    CoversPoint = (pointsX >= mLeft And pointsX <= mLeft + DrawnSpan() _
        And pointsY >= mTop And pointsY <= mTop + mHeight)
End Function

' The width the control draws across: a badge as wide as its words, and
' a switch with its caption, which flips it, past its width.
Private Function DrawnSpan() As Double
    Select Case mKind
        Case KIND_BADGE
            DrawnSpan = BadgeSpan()
        Case KIND_TOGGLE
            DrawnSpan = mWidth + mToggleCaptionRoom
        Case Else
            DrawnSpan = mWidth
    End Select
End Function

' The part of this control under a sheet point, as the pointer watches
' name it: "" for the face; "minus" or "plus" on a stepper; "row" and a
' number for radio and check-list rows, 0 for select-all; "opt" and a
' number for an open list's rows, "optu" and "optd" for its pagers; and
' a transfer list's row, move-button, and paging-arrow parts.
Friend Function PartAtPoint(ByVal pointsX As Double, ByVal pointsY As Double) As String
    Dim slot As Long
    Dim itemTotal As Long

    If Not mItems Is Nothing Then itemTotal = mItems.Count
    Select Case mKind
        Case KIND_STEPPER
            If pointsX < mLeft + mHeight Then
                PartAtPoint = "minus"
            ElseIf pointsX > mLeft + mWidth - mHeight Then
                PartAtPoint = "plus"
            End If
        Case KIND_RADIO, KIND_CHECKLIST
            If itemTotal > 0 Then PartAtPoint = RowListPartAt(pointsX, pointsY)
        Case KIND_SELECT, KIND_COMBO
            If mSelectOpen Then PartAtPoint = ListPartAt(pointsY)
        Case KIND_TRANSFER
            PartAtPoint = TransferPartAt(pointsX, pointsY)
        Case KIND_DATE
            If mSelectOpen Then PartAtPoint = CalendarPartAt(pointsX, pointsY)
        Case KIND_TABLE
            PartAtPoint = TablePartAt(pointsX, pointsY)
        Case KIND_TABS
            If itemTotal > 0 And mAppliedOptionCount = itemTotal Then
                For slot = 1 To itemTotal
                    If pointsX - mLeft < mTabRights(slot) Then
                        PartAtPoint = "tab" & slot
                        Exit For
                    End If
                Next slot
            End If
    End Select
End Function

' A radio group's or check list's part at a point: "row" and the item's
' number (0 for select-all), or a windowed list's paging arrow, "lu" or
' "ld", as ApplyTransferScroller places them at the right edge.
Private Function RowListPartAt(ByVal pointsX As Double, ByVal pointsY As Double) As String
    Dim headerRows As Long
    Dim rowPitch As Double
    Dim windowRows As Long
    Dim slot As Long
    Dim areaTop As Double

    If mKind = KIND_CHECKLIST And mSelectAllRow Then headerRows = 1
    RowListLayout ItemCount, headerRows, rowPitch, windowRows
    areaTop = mTop + headerRows * rowPitch
    If windowRows < ItemCount _
        And pointsX >= mLeft + mWidth - PAGER_TARGET - 3 And pointsX <= mLeft + mWidth - 3 Then
        If pointsY >= areaTop + 3 And pointsY <= areaTop + 3 + PAGER_TARGET Then
            RowListPartAt = "lu"
            Exit Function
        ElseIf pointsY >= mTop + mHeight - PAGER_TARGET - 3 And pointsY <= mTop + mHeight - 3 Then
            RowListPartAt = "ld"
            Exit Function
        End If
    End If
    slot = Int((pointsY - mTop) / rowPitch) + 1 - headerRows
    If slot = 0 And headerRows = 1 Then
        RowListPartAt = "row0"
        Exit Function
    End If
    If slot < 1 Or slot > windowRows Then Exit Function
    slot = slot + mListOffset
    ' A check list's rows below the filter's last show nothing.
    If mKind = KIND_CHECKLIST Then slot = PanelShownItem(0, slot)
    If slot >= 1 And slot <= ItemCount Then RowListPartAt = "row" & slot
End Function

' The open list's part at a height: nothing on the face, else a row or
' a pager.
Private Function ListPartAt(ByVal pointsY As Double) As String
    Dim slot As Long
    Dim rowShift As Long
    Dim wanted As Long
    Dim matchTotal As Long

    If pointsY >= mTop And pointsY <= mTop + mHeight Then Exit Function
    If mListMatches Is Nothing Then Exit Function
    matchTotal = mListMatches.Count
    wanted = matchTotal - mListOffset
    If wanted > mListRows Then wanted = mListRows
    If matchTotal > mListRows Then rowShift = 1
    If pointsY < ListTop() Then Exit Function
    slot = Int((pointsY - ListTop()) / DropRowPitch())
    If rowShift = 1 And slot = 0 Then
        ListPartAt = "optu"
    ElseIf slot - rowShift + 1 <= wanted Then
        ListPartAt = "opt" & (slot - rowShift + 1)
    ElseIf slot - rowShift = wanted And rowShift = 1 Then
        ListPartAt = "optd"
    End If
End Function

' A transfer list's part at a point: a move button, a panel's paging
' arrow, or a row, named as the list draws them.
Private Function TransferPartAt(ByVal pointsX As Double, ByVal pointsY As Double) As String
    Dim panelW As Double
    Dim panelTop As Double
    Dim panelH As Double
    Dim rightX As Double
    Dim btnX As Double
    Dim btnTop As Double
    Dim slot As Long

    If mItems Is Nothing Or mChosenItems Is Nothing Then Exit Function
    TransferLayout panelW, panelTop, panelH, rightX, btnX, btnTop
    If mReorderable And pointsY >= mTop - 1 And pointsY < panelTop Then
        If pointsX >= ReorderArrowLeft(rightX, panelW, 1) Then
            If pointsX <= ReorderArrowLeft(rightX, panelW, 1) + PAGER_TARGET Then
                TransferPartAt = "mvd"
            End If
        ElseIf pointsX >= ReorderArrowLeft(rightX, panelW, 0) Then
            If pointsX <= ReorderArrowLeft(rightX, panelW, 0) + PAGER_TARGET Then
                TransferPartAt = "mvu"
            End If
        End If
        Exit Function
    End If
    If pointsY < panelTop Or pointsY > panelTop + panelH Then Exit Function
    If pointsX >= btnX And pointsX <= btnX + TRANSFER_BUTTON_W Then
        slot = Int((pointsY - btnTop) / (TRANSFER_BUTTON_H + TRANSFER_GAP))
        If slot < 0 Or slot > 3 Then Exit Function
        If pointsY > btnTop + slot * (TRANSFER_BUTTON_H + TRANSFER_GAP) _
            + TRANSFER_BUTTON_H Then Exit Function
        Select Case slot
            Case 0
                TransferPartAt = "mvr"
            Case 1
                TransferPartAt = "mvar"
            Case 2
                TransferPartAt = "mvl"
            Case Else
                TransferPartAt = "mval"
        End Select
    ElseIf pointsX >= mLeft And pointsX <= mLeft + panelW Then
        TransferPartAt = TransferPanelPartAt("al", mLeft, panelTop, panelW, _
            panelH, PanelShownCount(0), mPanelOffset(0), pointsX, pointsY)
    ElseIf pointsX >= rightX And pointsX <= rightX + panelW Then
        TransferPartAt = TransferPanelPartAt("cl", rightX, panelTop, panelW, _
            panelH, PanelShownCount(1), mPanelOffset(1), pointsX, pointsY)
    End If
End Function

' Within one panel: its paging arrows, when the list outgrows it, then
' its rows. The arrows take the panel's prefix with "u" or "d".
Private Function TransferPanelPartAt( _
    ByVal partPrefix As String, _
    ByVal panelX As Double, _
    ByVal panelTop As Double, _
    ByVal panelW As Double, _
    ByVal panelH As Double, _
    ByVal itemTotal As Long, _
    ByVal scrollOffset As Long, _
    ByVal pointsX As Double, _
    ByVal pointsY As Double _
) As String
    Dim slot As Long

    If itemTotal > TransferRowCapacity() Then
        If pointsX >= panelX + panelW - PAGER_TARGET - 3 Then
            If pointsY <= panelTop + 3 + PAGER_TARGET Then
                TransferPanelPartAt = partPrefix & "u"
            ElseIf pointsY >= panelTop + panelH - PAGER_TARGET - 3 Then
                TransferPanelPartAt = partPrefix & "d"
            End If
            Exit Function
        End If
    End If
    If pointsY < panelTop + 3 Then Exit Function
    slot = Int((pointsY - panelTop - 3) / TRANSFER_ROW_H) + 1
    If slot <= itemTotal - scrollOffset And slot <= TransferRowCapacity() Then
        TransferPanelPartAt = partPrefix & slot
    End If
End Function

' The transfer list's panels and move buttons, in points.
Private Sub TransferLayout( _
    ByRef panelW As Double, _
    ByRef panelTop As Double, _
    ByRef panelH As Double, _
    ByRef rightX As Double, _
    ByRef btnX As Double, _
    ByRef btnTop As Double _
)
    panelW = (mWidth - TRANSFER_BUTTON_W - 4 * TRANSFER_GAP) / 2
    If panelW < 40 Then panelW = 40
    panelTop = mTop + TRANSFER_HEADER_H
    panelH = mHeight - TRANSFER_HEADER_H
    If panelH < 30 Then panelH = 30
    rightX = mLeft + panelW + TRANSFER_BUTTON_W + 4 * TRANSFER_GAP
    btnX = mLeft + panelW + 2 * TRANSFER_GAP
    btnTop = panelTop + (panelH - (4 * TRANSFER_BUTTON_H + 3 * TRANSFER_GAP)) / 2
    If btnTop < panelTop Then btnTop = panelTop
End Sub

' The words the control's tooltip shows: DisabledReason while it is
' disabled and has one, else Tooltip, with the shortcut after it or alone,
' as Office shows one.
Friend Function TooltipWords() As String
    If Not mEnabled And LenB(mDisabledReason) > 0 Then
        TooltipWords = mDisabledReason
    Else
        TooltipWords = mTooltip
        If LenB(mShortcut) > 0 Then
            If LenB(TooltipWords) > 0 Then
                TooltipWords = TooltipWords & " (" & ShortcutLabel(mShortcut) & ")"
            Else
                TooltipWords = ShortcutLabel(mShortcut)
            End If
        End If
    End If
End Function

' The tooltip, in inverse colors: DisabledReason while the control is
' disabled and has one, else Tooltip. It fits its words, wrapping past
' TIP_MAX_WIDTH. A control no taller than a field row keeps its whole
' drawing clear: the tip sits below the hint or message, or above the
' caption when the window has no room below. On a taller control, a table
' or a list, the tip sits under the pointer, flipping above it or left to
' stay in view. None while the control's list or calendar is open, which
' the tip would cover. False when there is nothing to show; the tip's
' edges come back for the pointer watch.
Friend Function DrawTooltip( _
    ByVal pointsX As Double, _
    ByVal pointsY As Double, _
    ByRef tipLeft As Double, _
    ByRef tipTop As Double, _
    ByRef tipRight As Double, _
    ByRef tipBottom As Double _
) As Boolean
    Dim tipText As String
    Dim tipShape As Shape
    Dim hostApp As ReDimUI
    Dim themeValue As ReDimUI
    Dim tipWidth As Double
    Dim tipHeight As Double
    Dim spanTop As Double
    Dim spanBottom As Double
    Dim viewLeft As Double
    Dim viewTop As Double
    Dim viewWidth As Double
    Dim viewHeight As Double

    If mSelectOpen Then Exit Function
    tipText = TooltipWords()
    If LenB(tipText) = 0 Then Exit Function
    Set hostApp = OwnerApp
    Set themeValue = hostApp.Theme
    Set tipShape = EnsurePartShape(hostApp.Sheet, "tt", msoShapeRoundedRectangle)
    PaintPart tipShape, themeValue.OnSurfaceColor
    StyleTextPart tipShape, tipText, msoAlignLeft, themeValue.BaseFontSize - 1, False, _
        themeValue.SurfaceColor, themeValue, 7, 7, 3
    With tipShape.TextFrame2
        .AutoSize = msoAutoSizeShapeToFitText
        ' A long tip wraps. Office refits a shape to its text only when the
        ' text or the fit changes, so the fit goes off and on again for the
        ' height to follow the wrap.
        If tipShape.Width > TIP_MAX_WIDTH Then
            .WordWrap = msoTrue
            tipShape.Width = TIP_MAX_WIDTH
            .AutoSize = msoAutoSizeNone
            .AutoSize = msoAutoSizeShapeToFitText
        End If
    End With
    tipWidth = tipShape.Width
    tipHeight = tipShape.Height
    hostApp.ResolveViewport viewLeft, viewTop, viewWidth, viewHeight
    tipLeft = pointsX
    If tipLeft + tipWidth > viewLeft + viewWidth Then
        tipLeft = viewLeft + viewWidth - tipWidth - 4
    End If
    If tipLeft < 0 Then tipLeft = 0
    If mHeight <= TIP_BELOW_MAX_H Then
        DrawingSpan spanTop, spanBottom
        tipTop = spanBottom + 4
        If tipTop + tipHeight > viewTop + viewHeight Then
            tipTop = spanTop - tipHeight - 4
        End If
    Else
        ' Above the pointer when there is no room below, as far clear as it
        ' would sit below, since the pointer reaching a tip puts it away.
        tipTop = pointsY + 18
        If tipTop + tipHeight > viewTop + viewHeight Then
            tipTop = pointsY - tipHeight - 18
        End If
    End If
    If tipTop < 0 Then tipTop = 0
    tipShape.Left = tipLeft
    tipShape.Top = tipTop
    ShowPart tipShape, msoTrue
    tipShape.ZOrder msoBringToFront
    tipRight = tipLeft + tipWidth
    tipBottom = tipTop + tipHeight
    DrawTooltip = True
End Function

' The span a control's drawing takes, top to bottom: the control, the
' caption above it, and the hint, message, or count below it.
Private Sub DrawingSpan(ByRef spanTop As Double, ByRef spanBottom As Double)
    Dim noteSize As Double

    noteSize = mFontSize
    If noteSize <= 0 Then noteSize = OwnerApp.Theme.BaseFontSize
    spanTop = mTop
    spanBottom = mTop + mHeight
    If LenB(mAppliedCaptionSig) > 0 Then spanTop = mTop - noteSize - 7
    If LenB(mAppliedHintSig) > 0 Or LenB(mAppliedMessageSig) > 0 _
        Or LenB(mAppliedCountSig) > 0 Then spanBottom = mTop + mHeight + noteSize + 6
End Sub

' True while this control's drop list or calendar is open.
Friend Property Get ListIsOpen() As Boolean
    ListIsOpen = mSelectOpen
End Property

Friend Sub ClearTooltipPart()
    On Error Resume Next
    OwnerApp.Sheet.Shapes(ShapeName & PART_SEPARATOR & "tt").Delete
    On Error GoTo 0
End Sub

' True for a visible, enabled control with a part a held press repeats,
' whose presses the pump watches while its sheet is in front: a stepper,
' a transfer list, and a table, radio group, or check list while its
' pagers show. An open list or calendar keeps a watch of its own. The
' table's and lists' pagers repeated only when something else kept the
' pump running.
Friend Function NeedsPressWatch() As Boolean
    If Not mVisible Or Not mEnabled Or mBusy Then Exit Function
    Select Case mKind
        Case KIND_STEPPER, KIND_TRANSFER
            NeedsPressWatch = True
        Case KIND_TABLE
            NeedsPressWatch = LenB(mAppliedTableFootSig) > 0 And mAppliedTableFootSig <> "?"
        Case KIND_RADIO, KIND_CHECKLIST
            NeedsPressWatch = LenB(mAppliedRowScrollSig) > 0
    End Select
End Function

' The parts a held press repeats.
Friend Function RepeatsPart(ByVal partName As String) As Boolean
    If Not mVisible Or Not mEnabled Or mBusy Then Exit Function
    Select Case mKind
        Case KIND_STEPPER
            RepeatsPart = (partName = "minus" Or partName = "plus")
        Case KIND_SELECT, KIND_COMBO
            RepeatsPart = mSelectOpen And (partName = "optu" Or partName = "optd")
        Case KIND_DATE
            RepeatsPart = mSelectOpen And (partName = "cp" Or partName = "cn")
        Case KIND_TABLE
            RepeatsPart = (partName = "tp" Or partName = "tn")
        Case KIND_RADIO, KIND_CHECKLIST
            RepeatsPart = (partName = "lu" Or partName = "ld")
        Case KIND_TRANSFER
            Select Case partName
                Case "alu", "ald", "clu", "cld"
                    RepeatsPart = True
            End Select
    End Select
End Function

Friend Sub BeginHold()
    mHoldValueAtStart = mValue
End Sub

' One repeat of a held part: a stepper step, which writes its state but
' leaves OnChange to the release, or a page of a list.
Friend Sub RepeatPart(ByVal hostApp As ReDimUI, ByVal partName As String)
    Select Case partName
        Case "minus"
            SetStepperValue hostApp, mValue - mSliderStep
        Case "plus"
            SetStepperValue hostApp, mValue + mSliderStep
        Case "optu", "optd"
            PageDropList (partName = "optd")
        Case "cp", "cn"
            If mSelectOpen Then TurnCalendarMonth IIf(partName = "cp", -1, 1)
        Case "tp", "tn"
            PageTable IIf(partName = "tp", -1, 1)
        Case "lu", "ld"
            PageRowList (partName = "ld")
        Case Else
            PageTransferPanel partName
    End Select
End Sub

' A hold that repeated swallows its release click and, for a stepper
' that moved, runs OnChange once.
Friend Sub EndHold(ByVal hostApp As ReDimUI, ByVal repeated As Boolean)
    If Not repeated Then Exit Sub
    mHoldSuppressUntilMs = GetTickCount64() + 400
    If mKind = KIND_STEPPER And mValue <> mHoldValueAtStart Then
        On Error GoTo HandlerFailed
        RunClickHandlers hostApp
    End If
    Exit Sub
HandlerFailed:
    hostApp.ReportAppError HandlerFailureText(Me, mClickProc, Err.Number, Err.Description)
End Sub

' The words of an item in a transfer panel: 0 the available, 1 the chosen.
Private Function TransferItemWords(ByVal panelIndex As Long, ByVal itemIndex As Long) As String
    If panelIndex = 0 Then
        TransferItemWords = ItemAt(itemIndex)
    Else
        TransferItemWords = ChosenTextAt(itemIndex)
    End If
End Function

' The second click on the same row within the Windows double-click time
' is a double click.
Private Function RowDoubleClicked(ByVal partName As String) As Boolean
    Dim nowMs As LongLong

    nowMs = GetTickCount64()
    If partName = mLastRowClickPart _
        And nowMs - mLastRowClickMs <= GetDoubleClickTime() Then
        RowDoubleClicked = True
        mLastRowClickPart = vbNullString
    Else
        mLastRowClickPart = partName
        mLastRowClickMs = nowMs
    End If
End Function

' Moves one row's item across. The panel's other selected rows stay
' selected, their numbers closing over the moved row, and are in place
' before OnChange runs, so a handler that sets the lists keeps its own.
Private Sub MoveTransferRow( _
    ByVal hostApp As ReDimUI, _
    ByVal rightward As Boolean, _
    ByVal itemIndex As Long _
)
    Dim priorSelection As Collection
    Dim keptSelection As Collection
    Dim soleRow As Collection
    Dim entry As Variant
    Dim fromPanel As Long

    EnsureTransferCollections
    fromPanel = IIf(rightward, 0, 1)
    Set priorSelection = mPanelSel(fromPanel)
    Set keptSelection = New Collection
    For Each entry In priorSelection
        If CLng(entry) < itemIndex Then
            keptSelection.Add CLng(entry)
        ElseIf CLng(entry) > itemIndex Then
            keptSelection.Add CLng(entry) - 1
        End If
    Next entry
    Set soleRow = New Collection
    soleRow.Add itemIndex
    Set mPanelSel(fromPanel) = soleRow
    If Not TransferSelected(hostApp, rightward, keptSelection) Then
        Set mPanelSel(fromPanel) = priorSelection
    End If
End Sub

' A press on a transfer row, held and moved: along its panel it selects
' the rows from the pressed one to the one under the pointer; onto the
' other panel it outlines that panel, and the release there moves the
' pressed row, or the whole selection when the row is part of it. The
' release click after either is swallowed.
Private Sub TickTransferDrag(ByVal hostApp As ReDimUI, ByVal buttonDown As Boolean)
    Dim pointsX As Double
    Dim pointsY As Double
    Dim panelAt As Long
    Dim rowAt As Long
    Dim rowSelected As Boolean
    Dim pointerKnown As Boolean

    If buttonDown Or mRowDragOn Then
        pointerKnown = ReDimUI.FramePointer(pointsX, pointsY)
    End If
    If buttonDown And Not mRowDragPrevDown Then
        mRowDragOn = False
        If mVisible And mEnabled And Not mBusy And pointerKnown Then
            If SheetInFront(hostApp) And Not PressClaimedByChrome(hostApp) Then
                If TransferRowOf(PartAtPoint(pointsX, pointsY), panelAt, rowAt) Then
                    mRowDragOn = True
                    mRowDragPanel = panelAt
                    mRowDragFrom = rowAt
                    mRowDragMode = 0
                End If
            End If
        End If
    ElseIf buttonDown And mRowDragOn And pointerKnown Then
        panelAt = TransferPanelAt(pointsX, pointsY)
        If panelAt >= 0 And panelAt <> mRowDragPanel Then
            mRowDragMode = 2
            SetDropPanel panelAt + 1
        Else
            SetDropPanel 0
            If TransferRowOf(PartAtPoint(pointsX, pointsY), panelAt, rowAt) Then
                If panelAt = mRowDragPanel And (rowAt <> mRowDragFrom _
                    Or mRowDragMode = 1) Then
                    mRowDragMode = 1
                    SelectTransferRange mRowDragPanel, mRowDragFrom, rowAt
                End If
            End If
        End If
    ElseIf Not buttonDown And mRowDragOn Then
        mRowDragOn = False
        SetDropPanel 0
        ' A list disabled or busy since the press drops nothing.
        If mRowDragMode = 2 And pointerKnown And mVisible And mEnabled And Not mBusy Then
            If TransferPanelAt(pointsX, pointsY) = 1 - mRowDragPanel Then
                rowSelected = IndexSetHas(mPanelSel(mRowDragPanel), mRowDragFrom)
                If rowSelected Then
                    TransferSelected hostApp, (mRowDragPanel = 0)
                Else
                    MoveTransferRow hostApp, (mRowDragPanel = 0), mRowDragFrom
                End If
            End If
        End If
        If mRowDragMode <> 0 Then mHoldSuppressUntilMs = GetTickCount64() + 400
        mRowDragMode = 0
    End If
    mRowDragPrevDown = buttonDown
End Sub

' A row part's panel (0 left, 1 right) and item number.
Private Function TransferRowOf( _
    ByVal partName As String, _
    ByRef panelAt As Long, _
    ByRef rowAt As Long _
) As Boolean
    If Len(partName) < 3 Then Exit Function
    If Not IsNumeric(Mid$(partName, 3)) Then Exit Function
    Select Case Left$(partName, 2)
        Case "al"
            panelAt = 0
        Case "cl"
            panelAt = 1
        Case Else
            Exit Function
    End Select
    rowAt = PanelShownItem(panelAt, mPanelOffset(panelAt) + CLng(Mid$(partName, 3)))
    TransferRowOf = (rowAt > 0)
End Function

' The panel under a point, rows and empty space alike: 0 left, 1 right,
' -1 neither.
Private Function TransferPanelAt(ByVal pointsX As Double, ByVal pointsY As Double) As Long
    Dim panelW As Double
    Dim panelTop As Double
    Dim panelH As Double
    Dim rightX As Double
    Dim btnX As Double
    Dim btnTop As Double

    TransferPanelAt = -1
    TransferLayout panelW, panelTop, panelH, rightX, btnX, btnTop
    If pointsY < panelTop Or pointsY > panelTop + panelH Then Exit Function
    If pointsX >= mLeft And pointsX <= mLeft + panelW Then
        TransferPanelAt = 0
    ElseIf pointsX >= rightX And pointsX <= rightX + panelW Then
        TransferPanelAt = 1
    End If
End Function

' The panel's selection becomes the rows between two, both included.
Private Sub SelectTransferRange( _
    ByVal panelIndex As Long, _
    ByVal fromRow As Long, _
    ByVal toRow As Long _
)
    Dim rangeRows As Collection
    Dim rowNo As Long
    Dim stepDirection As Long

    Set rangeRows = New Collection
    fromRow = PanelShownPosition(panelIndex, fromRow)
    rowNo = PanelShownPosition(panelIndex, toRow)
    If fromRow = 0 Or rowNo = 0 Then Exit Sub
    stepDirection = IIf(rowNo >= fromRow, 1, -1)
    For rowNo = fromRow To rowNo Step stepDirection
        rangeRows.Add PanelShownItem(panelIndex, rowNo)
    Next rowNo
    Set mPanelSel(panelIndex) = rangeRows
    PlaceKeyCursor panelIndex, toRow
    Touch
End Sub

Private Sub SetDropPanel(ByVal panelNumber As Long)
    If mDropPanel = panelNumber Then Exit Sub
    mDropPanel = panelNumber
    Touch
End Sub

' The drop target panel's edge takes the accent, two points wide.
Private Sub SyncTransferDropTarget( _
    ByVal mainShape As Shape, _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim panelShape As Shape
    Dim panelNumber As Long

    If mDropPanel = mAppliedDropPanel Then Exit Sub
    On Error Resume Next
    For panelNumber = 1 To 2
        If panelNumber = 1 Then
            Set panelShape = mainShape
        Else
            Set panelShape = hostSheet.Shapes(ShapeName & PART_SEPARATOR & "rp")
        End If
        If panelNumber = mDropPanel Then
            panelShape.Line.ForeColor.RGB = themeValue.PrimaryColor
            panelShape.Line.Weight = 2
        Else
            panelShape.Line.ForeColor.RGB = themeValue.BorderColor
            panelShape.Line.Weight = 1
        End If
    Next panelNumber
    On Error GoTo 0
    mAppliedDropPanel = mDropPanel
End Sub

' A transfer panel's paging arrow moves its window a page less a row:
' "alu" and "ald" page the available panel, "clu" and "cld" the chosen.
Private Sub PageTransferPanel(ByVal partName As String)
    Dim transferPage As Long
    Dim panelIndex As Long

    Select Case partName
        Case "alu", "ald"
            panelIndex = 0
        Case "clu", "cld"
            panelIndex = 1
        Case Else
            Exit Sub
    End Select
    EnsureTransferCollections
    transferPage = TransferRowCapacity() - 1
    If transferPage < 1 Then transferPage = 1
    If Right$(partName, 1) = "u" Then transferPage = -transferPage
    mPanelOffset(panelIndex) = mPanelOffset(panelIndex) + transferPage
    If mPanelOffset(panelIndex) < 0 Then mPanelOffset(panelIndex) = 0
    Touch
End Sub

' Pointer effects set and clear the look; controls that draw none keep
' no state and cost no repaint.
Friend Sub SetPointerLook( _
    ByVal hoveredOn As Boolean, _
    ByVal partName As String, _
    ByVal pressedOn As Boolean _
)
    If hoveredOn Then
        If Not OwnerApp.PointerEffectsOn Then Exit Sub
        If Not IsInteractiveKind() Then Exit Sub
    ElseIf Not mHovered Then
        Exit Sub
    End If
    If mHovered = hoveredOn And mHoveredPart = partName _
        And mHoverPressed = pressedOn Then Exit Sub
    mHovered = hoveredOn
    mHoveredPart = partName
    mHoverPressed = pressedOn
    Touch
End Sub

Friend Property Get PointerEffectsOn() As Boolean
    PointerEffectsOn = mPointerEffects
End Property

' An open list's highlight follows a moving pointer onto its rows, as a
' Windows list does; Enter from a combo or a keyboard-focused select then
' takes that row.
Friend Sub FollowListPointer(ByVal partName As String)
    Dim rowNumber As Long

    If Not mSelectOpen Then Exit Sub
    If Not OwnerApp.PointerEffectsOn Then Exit Sub
    If Left$(partName, 3) <> "opt" Then Exit Sub
    If Not IsNumeric(Mid$(partName, 4)) Then Exit Sub
    rowNumber = CLng(Mid$(partName, 4))
    If Not ItemPickable(ListItemAtRow(rowNumber)) Then Exit Sub
    If mListOffset + rowNumber = mListHighlight Then Exit Sub
    mListHighlight = mListOffset + rowNumber
    Touch
End Sub

' The pointer look of a fill: under PointerEffects it moves toward its
' ink by the theme's tints, 8 percent while the part is hovered and 16
' while it is pressed unless WithPointerTint changed them, the state
' layers Material Design draws.
Private Function PointerTint( _
    ByVal baseColor As Long, _
    ByVal inkColor As Long, _
    Optional ByVal partName As String _
) As Long
    PointerTint = baseColor
    If Not mHovered Or mHoveredPart <> partName Then Exit Function
    If Not mEnabled Or mBusy Then Exit Function
    With OwnerApp.Theme
        If mHoverPressed Then
            PointerTint = BlendRgb(baseColor, inkColor, .PressTintPercent / 100)
        Else
            PointerTint = BlendRgb(baseColor, inkColor, .HoverTintPercent / 100)
        End If
    End With
End Function

' True when the pointer is on the part, for looks that are not tints.
Private Function PointerOn(Optional ByVal partName As String) As Boolean
    PointerOn = mHovered And mHoveredPart = partName And mEnabled And Not mBusy
End Function

' The pointer's look on one part as a digit a row key carries: 2 on it,
' 6 pressing it, else 0.
Private Function PointerLookCode(ByVal partName As String) As Long
    If Not PointerOn(partName) Then Exit Function
    If mHoverPressed Then
        PointerLookCode = 6
    Else
        PointerLookCode = 2
    End If
End Function

' The pointer look as a signature fragment, for the part caches.
Private Function PointerKey() As String
    If mHovered Then PointerKey = mHoveredPart & IIf(mHoverPressed, "!", "?")
End Function

Private Function BlendRgb( _
    ByVal fromColor As Long, _
    ByVal towardColor As Long, _
    ByVal mixWeight As Double _
) As Long
    Dim redPart As Long
    Dim greenPart As Long
    Dim bluePart As Long

    redPart = (fromColor And &HFF&) + _
        ((towardColor And &HFF&) - (fromColor And &HFF&)) * mixWeight
    greenPart = ((fromColor \ &H100&) And &HFF&) + _
        (((towardColor \ &H100&) And &HFF&) - ((fromColor \ &H100&) And &HFF&)) * mixWeight
    bluePart = ((fromColor \ &H10000) And &HFF&) + _
        (((towardColor \ &H10000) And &HFF&) - ((fromColor \ &H10000) And &HFF&)) * mixWeight
    BlendRgb = RGB(redPart, greenPart, bluePart)
End Function

Friend Sub BeginSlideDrag(ByVal hostApp As ReDimUI, ByVal fraction As Double)
    mSlideTracking = True
    mSlideValueAtEngage = mValue
    SlideToFraction hostApp, fraction, False
    Touch
End Sub

Friend Sub ContinueSlideDrag(ByVal hostApp As ReDimUI, ByVal fraction As Double)
    If Not mSlideTracking Then Exit Sub
    SlideToFraction hostApp, fraction, False
End Sub

' Release: fire OnChange once if the session moved the value, and swallow
' the OnAction click Excel is about to deliver for the same release.
Friend Sub EndSlideDrag()
    If Not mSlideTracking Then Exit Sub
    mSlideTracking = False
    mSlideSuppressUntilMs = GetTickCount64() + 400
    Touch
    If mValue <> mSlideValueAtEngage Then
        RunChangeHandler OwnerApp
    End If
End Sub

Friend Property Get IsSlideDragging() As Boolean
    IsSlideDragging = mSlideTracking
End Property

' A slider on the active sheet keeps the pump armed so the press edge is
' never missed. Idle cost is one key-state poll per frame.
Friend Function NeedsDragWatch(ByVal hostSheet As Worksheet) As Boolean
    If mKind <> KIND_SLIDEBAR Then Exit Function
    If Not mVisible Or Not mEnabled Then Exit Function
    On Error Resume Next
    NeedsDragWatch = (hostSheet Is ActiveSheet)
    On Error GoTo 0
End Function

Private Function CursorOverTrack() As Boolean
    Dim pointsX As Double
    Dim pointsY As Double

    If Not PointerPoints(pointsX, pointsY) Then Exit Function
    If pointsX < mLeft - 8 Or pointsX > mLeft + mWidth + 8 Then Exit Function
    If pointsY < mTop - 4 Or pointsY > mTop + mHeight + 4 Then Exit Function
    CursorOverTrack = True
End Function

' Horizontal only: a drag keeps tracking while the cursor strays above or
' below the grid, where its vertical position cannot be mapped.
Private Function CursorTrackFraction() As Double
    Dim screenPoint As RdxScreenPoint
    Dim cursorPoints As Double
    Dim overriddenY As Double

    CursorTrackFraction = -1
    If Not ReDimUI.PointerOverride(cursorPoints, overriddenY) Then
        If GetCursorPos(screenPoint) = 0 Then Exit Function
        cursorPoints = ScreenToSheetPoints(screenPoint.pixelX, False)
        If cursorPoints = UNMAPPABLE_POINTS Then Exit Function
    End If
    If mWidth <= 0 Then Exit Function
    CursorTrackFraction = (cursorPoints - mLeft) / mWidth
    If CursorTrackFraction < 0 Then CursorTrackFraction = 0
    If CursorTrackFraction > 1 Then CursorTrackFraction = 1
End Function

' Maps a screen pixel to absolute sheet points along one axis.
' PointsToScreenPixelsX and Y are misnamed on current Excel builds: their
' input is document PIXELS (measured slope exactly 1 at any zoom, while
' scrolling shifts the origin by the true pixels-per-point). The
' conversion is therefore chosen empirically: if the measured slope
' matches DPI times zoom it is a real points input; if the slope is 1
' the input is pixels and DPI times zoom converts. Under either contract
' (px - f(0)) / conversion yields absolute points, scroll already
' accounted for by f(0).
Friend Function ScreenToSheetPoints(ByVal screenPx As Long, ByVal alongY As Boolean) As Double
    Dim originPx As Double
    Dim referencePx As Double
    Dim measuredSlope As Double
    Dim dpiSlope As Double
    Dim pixelsPerPoint As Double

    ScreenToSheetPoints = UNMAPPABLE_POINTS
    On Error GoTo Unmappable
    If alongY Then
        originPx = ActiveWindow.PointsToScreenPixelsY(0)
        referencePx = ActiveWindow.PointsToScreenPixelsY(1000)
    Else
        originPx = ActiveWindow.PointsToScreenPixelsX(0)
        referencePx = ActiveWindow.PointsToScreenPixelsX(1000)
    End If
    measuredSlope = (referencePx - originPx) / 1000#
    dpiSlope = ScreenPixelsPerPoint(alongY)
    On Error GoTo 0
    If measuredSlope <= 0 Then Exit Function
    If Abs(measuredSlope - dpiSlope) < 0.02 Then
        pixelsPerPoint = measuredSlope
    ElseIf Abs(measuredSlope - 1#) < 0.02 Then
        pixelsPerPoint = dpiSlope
    Else
        pixelsPerPoint = measuredSlope
    End If
    ScreenToSheetPoints = (screenPx - originPx) / pixelsPerPoint
    Exit Function

Unmappable:
    ScreenToSheetPoints = UNMAPPABLE_POINTS
End Function

' Screen pixels per sheet point along one axis: the display's DPI, read
' once, times the window's zoom.
Private Function ScreenPixelsPerPoint(ByVal alongY As Boolean) As Double
    Static dotsPerInchX As Double
    Static dotsPerInchY As Double
    Dim dotsPerInch As Double
    Dim deviceContext As LongPtr

    If dotsPerInchX = 0 Then
        deviceContext = GetDC(0)
        If deviceContext <> 0 Then
            dotsPerInchX = GetDeviceCaps(deviceContext, LOGPIXELSX)
            dotsPerInchY = GetDeviceCaps(deviceContext, LOGPIXELSY)
            ReleaseDC 0, deviceContext
        End If
        If dotsPerInchX = 0 Then dotsPerInchX = 96
        If dotsPerInchY = 0 Then dotsPerInchY = 96
    End If
    If alongY Then
        dotsPerInch = dotsPerInchY
    Else
        dotsPerInch = dotsPerInchX
    End If
    On Error Resume Next
    ScreenPixelsPerPoint = dotsPerInch / 72# * ActiveWindow.Zoom / 100#
    On Error GoTo 0
    If ScreenPixelsPerPoint = 0 Then ScreenPixelsPerPoint = dotsPerInch / 72#
End Function

' The width in points a line of text takes in a font at a size, or 0 when
' it cannot be measured. GDI measures at a large em and the result
' scales, since at a field's size each character's advance would round
' to a pixel. Text that must fit is measured with it before Office has
' the text to lay out. A character the font lacks, such as Japanese in
' Segoe UI, Office draws from a fallback font that GDI does not measure
' alike; it counts a full em, which a CJK fallback takes, so such text
' cuts a little early instead of running over.
Friend Function TextWidthPoints( _
    ByVal lineText As String, _
    ByVal fontFace As String, _
    ByVal textSize As Double, _
    ByVal boldOn As Boolean _
) As Double
    Dim textExtent As RdxTextExtent
    Dim keptText As String
    Dim missingTotal As Long

    If Not IsFactory(Me) Then
        TextWidthPoints = ReDimUI.TextWidthPoints(lineText, fontFace, textSize, boldOn)
        Exit Function
    End If
    If LenB(lineText) = 0 Then Exit Function
    If Not SelectMeasureFont(fontFace, boldOn) Then Exit Function
    keptText = FontHeldText(lineText, missingTotal)
    If LenB(keptText) > 0 Then
        If GetTextExtentPoint32W(mMeasureDc, StrPtr(keptText), Len(keptText), textExtent) = 0 Then
            Exit Function
        End If
    End If
    TextWidthPoints = (textExtent.extentX + missingTotal * TEXT_MEASURE_EM) * textSize / _
        TEXT_MEASURE_EM
End Function

' The text less the characters the measure's font lacks, counted in
' missingTotal. Printable ASCII is in every text font, so only other
' text is checked.
Private Function FontHeldText(ByVal lineText As String, ByRef missingTotal As Long) As String
    Dim glyphIndices() As Integer
    Dim charNo As Long

    missingTotal = 0
    FontHeldText = lineText
    If Not lineText Like "*[! -~]*" Then Exit Function
    ReDim glyphIndices(1 To Len(lineText))
    If GetGlyphIndicesW(mMeasureDc, StrPtr(lineText), Len(lineText), VarPtr(glyphIndices(1)), _
        GGI_MARK_NONEXISTING_GLYPHS) <> Len(lineText) Then Exit Function
    FontHeldText = vbNullString
    For charNo = 1 To Len(lineText)
        If glyphIndices(charNo) = MISSING_GLYPH Then
            missingTotal = missingTotal + 1
        Else
            FontHeldText = FontHeldText & Mid$(lineText, charNo, 1)
        End If
    Next charNo
End Function

' The points each line of text adds in a font at a size, as Office spaces
' single lines, or 0 when it cannot be measured. Office spaces East Asian
' fonts looser than their metrics say (Meiryo takes 1.95 of its size,
' Microsoft YaHei 1.72, Segoe UI 1.33), so a scratch shape on the sheet
' measures each font, size, and weight once a session.
Friend Function LinePitchPoints( _
    ByVal hostSheet As Worksheet, _
    ByVal fontFace As String, _
    ByVal textSize As Double, _
    ByVal boldOn As Boolean _
) As Double
    Dim pitchKey As String
    Dim scratchShape As Shape
    Dim oneLine As Double

    If Not IsFactory(Me) Then
        LinePitchPoints = ReDimUI.LinePitchPoints(hostSheet, fontFace, textSize, boldOn)
        Exit Function
    End If
    If mLinePitches Is Nothing Then Set mLinePitches = New Collection
    pitchKey = fontFace & "|" & CStr(textSize) & "|" & CStr(boldOn)
    On Error Resume Next
    LinePitchPoints = mLinePitches.Item(pitchKey)
    On Error GoTo 0
    If LinePitchPoints > 0 Or hostSheet Is Nothing Then Exit Function
    On Error GoTo MeasureFailed
    Set scratchShape = hostSheet.Shapes.AddShape(msoShapeRectangle, 0, 0, 400, 200)
    With scratchShape.TextFrame2
        .WordWrap = msoFalse
        .TextRange.Text = "Xg"
        .TextRange.Font.Name = fontFace
        .TextRange.Font.Size = textSize
        .TextRange.Font.Bold = BoolToMso(boldOn)
        oneLine = .TextRange.BoundHeight
        .TextRange.Text = "Xg" & vbLf & "Xg"
        LinePitchPoints = .TextRange.BoundHeight - oneLine
    End With
    If LinePitchPoints > 0 Then mLinePitches.Add LinePitchPoints, pitchKey

DropScratch:
    On Error Resume Next
    If Not scratchShape Is Nothing Then scratchShape.Delete
    Exit Function

MeasureFailed:
    LinePitchPoints = 0
    Resume DropScratch
End Function

' Puts the font asked for into the text measure's device context, making
' the context the first time and the font when it changes; False when
' either cannot be made.
Private Function SelectMeasureFont(ByVal fontFace As String, ByVal boldOn As Boolean) As Boolean
    Dim fontKey As String
    Dim newFont As LongPtr

    If mMeasureDc = 0 Then mMeasureDc = CreateCompatibleDC(0)
    If mMeasureDc = 0 Then Exit Function
    fontKey = fontFace & "|" & CStr(boldOn)
    If fontKey <> mMeasureFontKey Then
        ' The new font goes in before the old one is let go, since a font
        ' still selected into a device context must not be deleted.
        newFont = CreateFontW(-TEXT_MEASURE_EM, 0, 0, 0, IIf(boldOn, 700, 400), 0, 0, 0, _
            1, 0, 0, 0, 0, StrPtr(fontFace))
        If newFont = 0 Then Exit Function
        SelectObject mMeasureDc, newFont
        If mMeasureFont <> 0 Then DeleteObject mMeasureFont
        mMeasureFont = newFont
        mMeasureFontKey = fontKey
    End If
    SelectMeasureFont = True
End Function

' Lets the text measure's device context go, then its font, which the
' context held until then.
Private Sub ReleaseTextMeasure()
    If mMeasureDc <> 0 Then DeleteDC mMeasureDc
    If mMeasureFont <> 0 Then DeleteObject mMeasureFont
    mMeasureFont = 0
    mMeasureDc = 0
    mMeasureFontKey = vbNullString
End Sub

Private Sub ApplyComboParts( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    ApplyListCaret hostSheet, themeValue, 12
    SyncDropList hostSheet, themeValue
End Sub

' The open drop list of a SelectBox or ComboBox: at most mListRows item
' rows from mListOffset, with a clickable pager row at each edge that has
' items beyond it. Rows map back to item indexes through mListMatches.
' The combo's keyboard highlight paints in the accent, the current item
' in the muted fill. Each window row keeps the state it was last drawn
' with, so an arrow key that moves the highlight rewrites two rows, not
' the window; a row whose frame held rewrites only its fill, text, and
' ink, and a row is brought to the front only when first drawn. A list
' that opens draws its first row and copies it for the rest.
Private Sub SyncDropList( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim optionShape As Shape
    Dim idx As Long
    Dim wanted As Long
    Dim itemIndex As Long
    Dim resolvedSize As Double
    Dim matchTotal As Long
    Dim aboveCount As Long
    Dim belowCount As Long
    Dim rowShift As Long
    Dim matchIndex As Long
    Dim rowPitch As Double
    Dim rowTop As Double
    Dim rowFill As Long
    Dim rowInk As Long
    Dim rowKey As String
    Dim rowFrame As String
    Dim rowText As String
    Dim rowLook As String
    Dim rowIsHeader As Boolean
    Dim boldAt As Long
    Dim boldLength As Long
    Dim priorKey As String
    Dim partCreated As Boolean
    Dim rowCopied As Boolean
    Dim styledRow As Shape
    Dim listSig As String
    Dim showEmpty As Boolean
    Dim listTopAt As Double
    Dim listPages As Boolean

    ' A closed list draws nothing, so it skips the match walk: an item
    ' change on a closed long list would otherwise rebuild every match.
    ' Every path that opens the list sets its window and highlight.
    If mSelectOpen Then
        Set mListMatches = BuildListMatches(hostSheet)
        matchTotal = mListMatches.Count
        If mListOffset > matchTotal - mListRows Then
            mListOffset = matchTotal - mListRows
        End If
        If mListOffset < 0 Then mListOffset = 0
        If mListHighlight > matchTotal Then mListHighlight = 0
        If mVisible Then
            wanted = matchTotal - mListOffset
            If wanted > mListRows Then wanted = mListRows
            aboveCount = mListOffset
            belowCount = matchTotal - mListOffset - wanted
            listPages = (matchTotal > mListRows)
        End If
    End If
    ' A list that pages keeps both pager rows in place at every page, the
    ' one with nothing beyond it drawn inert, so the rows and pagers never
    ' move under a pointer clicking through the pages.
    If listPages Then rowShift = 1
    rowPitch = DropRowPitch()
    resolvedSize = mFontSize
    If resolvedSize <= 0 Then resolvedSize = themeValue.BaseFontSize
    showEmpty = (mSelectOpen And mVisible And matchTotal = 0)
    listTopAt = ListTop()
    ' Keystrokes and repaints that leave the visible list identical (same
    ' window, rows, highlight, selection, direction, geometry, and theme)
    ' skip the shape work entirely.
    listSig = CStr(themeValue.ThemeRevision) & ":" & CStr(wanted) & ":" & _
        CStr(mValue) & ":" & CStr(mListOffset) & ":" & _
        CStr(mListHighlight) & ":" & CStr(aboveCount) & ":" & _
        CStr(belowCount) & ":" & CStr(listPages) & ":" & CStr(showEmpty) & ":" & _
        CStr(listTopAt) & ":" & CStr(mLeft) & ":" & CStr(mTop) & ":" & _
        CStr(mWidth) & ":" & CStr(mHeight) & ":" & CStr(resolvedSize) & _
        Chr$(2) & mListMatchesFilter & DisabledItemsSig()
    For idx = 1 To wanted
        itemIndex = CLng(mListMatches.Item(mListOffset + idx))
        listSig = listSig & "|" & CStr(itemIndex) & "=" & ItemAt(itemIndex)
    Next idx
    If mAppliedValid And listSig = mAppliedListSig Then Exit Sub
    mAppliedListSig = listSig
    If Not mAppliedValid Then
        ' The 0.17.0 inert indicator row is superseded by the pagers.
        DropPart hostSheet, "optm"
    End If
    SyncListPager hostSheet, themeValue, "optu", ChrW(9650), _
        aboveCount, listPages, listTopAt, resolvedSize, mAppliedPagerUpSig
    SyncEmptyRow hostSheet, themeValue, showEmpty, listTopAt, rowPitch, _
        resolvedSize
    EnsureRowStates mAppliedRowStates, wanted
    For idx = 1 To wanted
        matchIndex = mListOffset + idx
        itemIndex = CLng(mListMatches.Item(matchIndex))
        rowTop = listTopAt + (rowShift + idx - 1) * rowPitch
        If matchIndex = mListHighlight Then
            rowFill = themeValue.PrimaryColor
            rowInk = themeValue.OnPrimaryColor
        ElseIf itemIndex = CLng(mValue) Then
            rowFill = themeValue.MutedColor
            rowInk = themeValue.OnSurfaceColor
        Else
            rowFill = themeValue.SurfaceColor
            rowInk = themeValue.OnSurfaceColor
        End If
        rowIsHeader = IsGroupHeader(itemIndex)
        If rowIsHeader Or Not ItemPickable(itemIndex) Then
            rowInk = themeValue.OnMutedColor
        End If
        rowFrame = PartsState(themeValue) & ":" & CStr(rowTop) & ":" & _
            CStr(rowPitch) & ":" & CStr(resolvedSize)
        If mIsMenu Then
            rowText = CommandGlyphOf(ItemAt(itemIndex)) & vbTab & ItemAt(itemIndex)
        Else
            rowText = GutterText(itemIndex = CLng(mValue), ItemAt(itemIndex))
        End If
        ' A filtering combo bolds what the text matched in each row. The
        ' gutter leads every row and is never bold, so a text write
        ' clears an older match. A group header sits flush left, all
        ' bold.
        boldAt = 0
        boldLength = 0
        If rowIsHeader Then
            rowText = ItemAt(itemIndex)
            If LenB(rowText) > 0 Then
                boldAt = 1
                boldLength = Len(rowText)
            End If
        ElseIf LenB(mListMatchesFilter) > 0 Then
            boldAt = InStr(1, ItemAt(itemIndex), mListMatchesFilter, vbTextCompare)
            If boldAt > 0 Then
                boldAt = boldAt + Len(rowText) - Len(ItemAt(itemIndex))
                boldLength = Len(mListMatchesFilter)
            End If
        End If
        ' The key ends with the bold span, after its own separator, so a
        ' row that kept its look can tell a moved match from a new row.
        rowLook = rowFrame & Chr$(1) & CStr(rowFill) & ":" & _
            CStr(rowInk) & ":" & rowText
        rowKey = rowLook & Chr$(2) & CStr(boldAt) & "+" & CStr(boldLength)
        priorKey = mAppliedRowStates(idx)
        If rowKey <> priorKey Then
            mAppliedRowStates(idx) = rowKey
            ' A fresh row copies one drawn this pass, then takes only its
            ' own place, fill, words, and ink, as a row whose frame held does.
            Set optionShape = Nothing
            partCreated = False
            If LenB(priorKey) = 0 And Not styledRow Is Nothing Then
                Set optionShape = CopyPartShape(hostSheet, styledRow, "opt" & idx)
            End If
            rowCopied = Not optionShape Is Nothing
            If rowCopied Then
                optionShape.Left = ListSpanLeft()
                optionShape.Top = rowTop
            Else
                Set optionShape = EnsurePartShape( _
                    hostSheet, "opt" & idx, msoShapeRectangle, partCreated)
            End If
            If Not partCreated And Left$(priorKey, Len(rowLook) + 1) _
                = rowLook & Chr$(2) Then
                ' Same row, the match moved: only its letters change.
                MoveRowBold optionShape, Mid$(priorKey, Len(rowLook) + 2), _
                    boldAt, boldLength
            ElseIf rowCopied Or (KeyFrame(priorKey) = rowFrame And Not partCreated) Then
                ' Same frame: only the fill, the text, and the ink move.
                ' A group header's bold first letter would spread over
                ' the text written after it, so grouped lists reset it.
                optionShape.Fill.ForeColor.RGB = rowFill
                With optionShape.TextFrame2.TextRange
                    .Text = rowText
                    .Font.Fill.ForeColor.RGB = rowInk
                    If mIsMenu Then StyleMenuRow optionShape.TextFrame2.TextRange, _
                        themeValue, rowText
                    If Not mGroupHeaders Is Nothing Then .Font.Bold = msoFalse
                    If boldAt > 0 Then
                        .Characters(boldAt, boldLength).Font.Bold = msoTrue
                    End If
                End With
            Else
                PlacePart optionShape, ListSpanLeft(), rowTop, ListSpanWidth(), rowPitch
                PaintPart optionShape, rowFill, themeValue.BorderColor, 1
                StyleTextPart optionShape, rowText, msoAlignLeft, resolvedSize, False, rowInk, _
                    themeValue, leftInset:=6, rightInset:=6, yInset:=2
                If boldAt > 0 Then
                    optionShape.TextFrame2.TextRange.Characters(boldAt, boldLength).Font.Bold = _
                        msoTrue
                End If
                If mIsMenu Then StyleMenuRow optionShape.TextFrame2.TextRange, _
                    themeValue, rowText
                If LenB(priorKey) = 0 Or partCreated Then
                    EnsureGutterTab optionShape
                End If
                ShowPart optionShape, msoTrue
                If LenB(priorKey) = 0 Then optionShape.ZOrder msoBringToFront
            End If
            Set styledRow = optionShape
        End If
    Next idx
    If wanted = 0 Then
        mListWidth = 0
    ElseIf mListWidth = 0 Or mListFitOffset <> mListOffset _
        Or mListFitFace <> CStr(mLeft) & ":" & CStr(mWidth) _
        Or mListFitFilter <> mListMatchesFilter & Chr$(1) & CStr(mItemsVersion) Then
        FitListWidth hostSheet, wanted, themeValue.FontName, resolvedSize
        ' The up pager drew before the rows; it follows the fitted width.
        SyncListPager hostSheet, themeValue, "optu", ChrW(9650), _
            aboveCount, listPages, listTopAt, resolvedSize, mAppliedPagerUpSig
    End If
    EnsureRowStates mAppliedRowStates, mAppliedOptionCount
    For idx = wanted + 1 To mAppliedOptionCount
        mAppliedRowStates(idx) = vbNullString
        DropPart hostSheet, "opt" & idx
    Next idx
    mAppliedOptionCount = wanted
    SyncListPager hostSheet, themeValue, "optd", ChrW(9660), _
        belowCount, listPages, listTopAt + (rowShift + wanted) * rowPitch, _
        resolvedSize, mAppliedPagerDownSig
End Sub

' A drop row that kept its item while its match changed: the letters
' that left the match lose bold and the ones that joined it gain it.
' priorSpan is the span the row was drawn with, as "at+length".
Private Sub MoveRowBold( _
    ByVal rowShape As Shape, _
    ByVal priorSpan As String, _
    ByVal boldAt As Long, _
    ByVal boldLength As Long _
)
    Dim priorAt As Long
    Dim priorLength As Long
    Dim splitAt As Long

    splitAt = InStr(1, priorSpan, "+")
    priorAt = CLng(Left$(priorSpan, splitAt - 1))
    priorLength = CLng(Mid$(priorSpan, splitAt + 1))
    With rowShape.TextFrame2.TextRange
        If priorAt = boldAt And boldAt > 0 Then
            If boldLength > priorLength Then
                .Characters(boldAt + priorLength, boldLength - priorLength) _
                    .Font.Bold = msoTrue
            ElseIf boldLength < priorLength Then
                .Characters(boldAt + boldLength, priorLength - boldLength) _
                    .Font.Bold = msoFalse
            End If
        Else
            If priorAt > 0 Then .Characters(priorAt, priorLength).Font.Bold = msoFalse
            If boldAt > 0 Then .Characters(boldAt, boldLength).Font.Bold = msoTrue
        End If
    End With
End Sub

' A list row's text: the check in the gutter when the row is marked,
' then a tab and the item, so marked and unmarked rows align.
Private Function GutterText(ByVal marked As Boolean, ByVal itemText As String) As String
    If marked Then
        GutterText = ChrW(10003) & vbTab & itemText
    Else
        GutterText = vbTab & itemText
    End If
End Function

' The tab stop the gutter aligns to. Shape text keeps it through later
' text writes, so rows check for it only when first drawn.
Private Sub EnsureGutterTab(ByVal rowShape As Shape)
    With rowShape.TextFrame2.TextRange.ParagraphFormat.TabStops
        If .Count = 0 Then .Add msoTabStopLeft, LIST_GUTTER
    End With
End Sub

' The inert row an open list shows when it has nothing to list, in
' muted italic: "No matches" under a combo's filter, "No items" in
' an empty select.
Private Sub SyncEmptyRow( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal showIt As Boolean, _
    ByVal rowTop As Double, _
    ByVal rowPitch As Double, _
    ByVal resolvedSize As Double _
)
    Dim emptyShape As Shape
    Dim emptyKey As String
    Dim emptyRowWords As String

    If showIt Then
        ' A filter that matches nothing is not an empty list.
        If mKind = KIND_COMBO Or LenB(mSelectFilter) > 0 Then
            emptyRowWords = Phrase(UI_NO_MATCHES)
        Else
            emptyRowWords = Phrase(UI_NO_ITEMS)
        End If
        emptyKey = PartsState(themeValue) & ":" & CStr(rowTop) & ":" & _
            CStr(rowPitch) & ":" & CStr(resolvedSize) & ":" & emptyRowWords
        If emptyKey = mAppliedEmptyRowSig Then Exit Sub
        mAppliedEmptyRowSig = emptyKey
        Set emptyShape = EnsurePartShape(hostSheet, "optn", msoShapeRectangle)
        PlacePart emptyShape, ListSpanLeft(), rowTop, ListSpanWidth(), rowPitch
        PaintPart emptyShape, themeValue.SurfaceColor, themeValue.BorderColor, 1
        StyleTextPart emptyShape, GutterText(False, emptyRowWords), msoAlignLeft, resolvedSize, _
            False, themeValue.OnMutedColor, themeValue, 6, 6, 2
        emptyShape.TextFrame2.TextRange.Font.Italic = msoTrue
        EnsureGutterTab emptyShape
        ShowPart emptyShape, msoTrue
        emptyShape.ZOrder msoBringToFront
    ElseIf LenB(mAppliedEmptyRowSig) > 0 Then
        mAppliedEmptyRowSig = vbNullString
        DropPart hostSheet, "optn"
    End If
End Sub

' Where an open list's rows run across: the face's span, or the width
' the list fitted to its rows.
Private Function ListSpanLeft() As Double
    If mListWidth > 0 Then
        ListSpanLeft = mListLeft
    Else
        ListSpanLeft = mLeft
    End If
End Function

Private Function ListSpanWidth() As Double
    If mListWidth > 0 Then
        ListSpanWidth = mListWidth
    Else
        ListSpanWidth = mWidth
    End If
End Function

' An open list runs as wide as its widest row needs, never narrower than
' its face, and ends at the face's right edge instead when it would pass
' the window's, as a native menu does; a SelectBox's or a combo's long
' item ran past the list's edge. A menu's rows, with their glyphs and
' shortcuts, are read as drawn; an item row is its gutter and its item,
' measured, in bold where a filter's match or a group header draws it,
' which costs a combo's keystroke far less than reading each row from
' Office. Rows paged or filtered into view, or items that change, can
' widen an open list but never narrow it, so it holds still while paging;
' a face that moved or resized fits it afresh.
Private Sub FitListWidth( _
    ByVal hostSheet As Worksheet, _
    ByVal rowTotal As Long, _
    ByVal fontFace As String, _
    ByVal resolvedSize As Double _
)
    Dim idx As Long
    Dim itemIndex As Long
    Dim rowNeed As Double
    Dim fitWidth As Double
    Dim fitLeft As Double
    Dim drawnLeft As Double
    Dim drawnWidth As Double
    Dim faceKey As String
    Dim viewLeft As Double
    Dim viewTop As Double
    Dim viewWidth As Double
    Dim viewHeight As Double

    ' The rows drew at the span the list had until now.
    drawnLeft = ListSpanLeft()
    drawnWidth = ListSpanWidth()
    faceKey = CStr(mLeft) & ":" & CStr(mWidth)
    fitWidth = mWidth
    If mListWidth > fitWidth And mListFitFace = faceKey Then fitWidth = mListWidth
    For idx = 1 To rowTotal
        If mIsMenu Then
            With hostSheet.Shapes(ShapeName & PART_SEPARATOR & "opt" & idx).TextFrame2
                rowNeed = .TextRange.BoundWidth + .MarginLeft + .MarginRight + 6
            End With
        Else
            itemIndex = CLng(mListMatches.Item(mListOffset + idx))
            rowNeed = WordsWidth(ItemAt(itemIndex), fontFace, resolvedSize, _
                IsGroupHeader(itemIndex) Or LenB(mListMatchesFilter) > 0) + LIST_GUTTER + 18
        End If
        If rowNeed > fitWidth Then fitWidth = rowNeed
    Next idx
    fitLeft = mLeft
    If fitWidth > mWidth Then
        OwnerApp.ResolveViewport viewLeft, viewTop, viewWidth, viewHeight
        If mLeft + fitWidth > viewLeft + viewWidth Then fitLeft = mLeft + mWidth - fitWidth
        If fitLeft < viewLeft Then fitLeft = viewLeft
    End If
    mListLeft = fitLeft
    mListWidth = fitWidth
    mListFitOffset = mListOffset
    mListFitFace = faceKey
    mListFitFilter = mListMatchesFilter & Chr$(1) & CStr(mItemsVersion)
    If Abs(fitLeft - drawnLeft) < 0.01 And Abs(fitWidth - drawnWidth) < 0.01 Then Exit Sub
    For idx = 1 To rowTotal
        With hostSheet.Shapes(ShapeName & PART_SEPARATOR & "opt" & idx)
            .Left = fitLeft
            .Width = fitWidth
        End With
    Next idx
End Sub

' The top edge of the open list: right under the face, or above it with
' its last row touching the face when the list opened upward.
Private Function ListTop() As Double
    If mListFlipped Then
        ListTop = mTop - DropListDepth()
    Else
        ListTop = mTop + mHeight
    End If
End Function

' A list that would run past the bottom of the visible window opens
' upward instead, when the window has more room above the face than
' below it. Decided once per opening, so a filter that shrinks the list
' never makes it jump sides.
Private Function ListOpensUpward() As Boolean
    Dim viewLeft As Double
    Dim viewTop As Double
    Dim viewWidth As Double
    Dim viewHeight As Double
    Dim shownRows As Long
    Dim fullDepth As Double
    Dim roomBelow As Double

    If mKind = KIND_DATE Then
        fullDepth = CAL_DEPTH + 2
    Else
        shownRows = ItemCount
        If shownRows > mListRows Then shownRows = mListRows
        If shownRows < 1 Then shownRows = 1
        fullDepth = shownRows * DropRowPitch()
        If ItemCount > mListRows Then fullDepth = fullDepth + 2 * mHeight
    End If
    OwnerApp.ResolveViewport viewLeft, viewTop, viewWidth, viewHeight
    roomBelow = viewTop + viewHeight - (mTop + mHeight)
    If fullDepth <= roomBelow Then Exit Function
    ListOpensUpward = (mTop - viewTop > roomBelow)
End Function

' The frame half of a stored row key (frame & Chr$(1) & content): when a
' row's new frame matches, only its content needs writing.
Private Function KeyFrame(ByVal storedKey As String) As String
    Dim splitAt As Long

    splitAt = InStr(1, storedKey, Chr$(1))
    If splitAt > 0 Then KeyFrame = Left$(storedKey, splitAt - 1)
End Function

' Grows a row-state array to hold at least rowsNeeded rows, keeping what
' it holds; an erased or never-sized array starts empty.
Private Sub EnsureRowStates(ByRef rowStates() As String, ByVal rowsNeeded As Long)
    Dim rowsHeld As Long

    If rowsNeeded < 1 Then Exit Sub
    On Error Resume Next
    rowsHeld = UBound(rowStates)
    Err.Clear
    On Error GoTo 0
    If rowsHeld >= rowsNeeded Then Exit Sub
    If rowsHeld = 0 Then
        ReDim rowStates(1 To rowsNeeded)
    Else
        ReDim Preserve rowStates(1 To rowsNeeded)
    End If
End Sub

' A SelectBox row is exactly the face height; a combo row runs two
' points taller.
Private Function DropRowPitch() As Double
    If mKind = KIND_COMBO Then
        DropRowPitch = mHeight + 2
    Else
        DropRowPitch = mHeight
    End If
End Function

' How far the open drop list reaches below the face: the drawn window of
' rows plus a pager row at each edge with items beyond it. Zero while the
' list is closed or not yet drawn.
Private Function DropListDepth() As Double
    Dim matchTotal As Long
    Dim shownRows As Long
    Dim rowShift As Long

    If Not mSelectOpen Or mListMatches Is Nothing Then Exit Function
    matchTotal = mListMatches.Count
    ' An empty list still shows its one inert row.
    If matchTotal = 0 Then
        DropListDepth = DropRowPitch()
        Exit Function
    End If
    shownRows = matchTotal - mListOffset
    If shownRows > mListRows Then shownRows = mListRows
    If shownRows < 0 Then shownRows = 0
    ' A list that pages draws both pager rows at every page.
    If matchTotal > mListRows Then rowShift = 1
    DropListDepth = (rowShift + shownRows) * DropRowPitch()
    If rowShift = 1 Then DropListDepth = DropListDepth + mHeight
End Function

' The item indexes the open list walks, in order. A SelectBox lists every
' item. A combo filters by its text (contains-match, case-insensitive),
' except while its list is pristine and the text names an item exactly:
' a picked or committed value reopens onto the whole list instead of
' trapping the user in its one match.
Private Function BuildListMatches(ByVal hostSheet As Worksheet) As Collection
    Dim filterText As String

    If mKind = KIND_COMBO Then
        filterText = FieldTextNow(hostSheet)
        If mFilterPristine Then
            If ExactItemMatch(filterText) > 0 Then filterText = vbNullString
        End If
    ElseIf mKind = KIND_SELECT Then
        filterText = mSelectFilter
    End If
    ' Matches are cached per filter text; any item change drops them.
    If Not mListMatches Is Nothing Then
        If filterText = mListMatchesFilter Then
            Set BuildListMatches = mListMatches
            Exit Function
        End If
    End If
    mListMatchesFilter = filterText
    Set BuildListMatches = FilterItems(filterText)
End Function

' Opens the list pristine, scrolled so the current item (the SelectBox
' selection, or the item a combo's text names) is the first row; the
' render clamps the window near the end of the list.
Private Sub OpenDropList(ByVal hostSheet As Worksheet)
    Dim currentItem As Long

    mSelectOpen = True
    NoteListOpened
    mFilterPristine = True
    mSelectFilter = vbNullString
    mListHighlight = 0
    If mKind = KIND_COMBO Then
        currentItem = ExactItemMatch(FieldTextNow(hostSheet))
    Else
        currentItem = CLng(mValue)
    End If
    ' A pristine list holds every item, so an item's row is its index.
    If currentItem >= 1 And currentItem <= ItemCount Then
        mListOffset = currentItem - 1
    Else
        mListOffset = 0
    End If
End Sub

Private Sub ToggleDropList(ByVal hostSheet As Worksheet)
    If mSelectOpen Then
        mSelectOpen = False
    Else
        OpenDropList hostSheet
    End If
    Touch
End Sub

' A pager row pages the window by its height less one row of overlap and
' keeps the list open. The combo's keyboard highlight resets so the next
' arrow press starts inside the visible window. A pager with nothing
' beyond it, at the first or last page, changes nothing.
Private Sub PageDropList(ByVal pageDown As Boolean)
    Dim pageRows As Long

    If pageDown Then
        If mListMatches Is Nothing Then Exit Sub
        If mListOffset >= mListMatches.Count - mListRows Then Exit Sub
    ElseIf mListOffset <= 0 Then
        Exit Sub
    End If
    pageRows = mListRows - 1
    If pageRows < 1 Then pageRows = 1
    If pageDown Then
        mListOffset = mListOffset + pageRows
    Else
        mListOffset = mListOffset - pageRows
        If mListOffset < 0 Then mListOffset = 0
    End If
    mListHighlight = 0
    Touch
End Sub

' The item index a clicked window row stands for, or 0 for a row the
' list no longer draws.
Private Function ListItemAtRow(ByVal windowRow As Long) As Long
    Dim matchIndex As Long

    If mListMatches Is Nothing Then Exit Function
    matchIndex = mListOffset + windowRow
    If matchIndex < 1 Or matchIndex > mListMatches.Count Then Exit Function
    ListItemAtRow = CLng(mListMatches.Item(matchIndex))
End Function

' A clickable paging row at a list edge: the arrow plus the count of
' items beyond that edge. Clicking pages the window. A list that pages
' draws both, and the one with nothing beyond it shows its arrow alone in
' muted ink, where a click pages nothing; a list that fits draws neither.
' appliedKey holds the state it was last drawn with: empty when absent,
' "?" when unknown after Render, which forces one redraw or one delete.
Private Sub SyncListPager( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI, _
    ByVal partName As String, _
    ByVal arrowGlyph As String, _
    ByVal beyondCount As Long, _
    ByVal listPages As Boolean, _
    ByVal rowTop As Double, _
    ByVal resolvedSize As Double, _
    ByRef appliedKey As String _
)
    Dim pagerShape As Shape
    Dim pagerKey As String
    Dim firstDraw As Boolean
    Dim pagerWords As String
    Dim pagerInk As Long

    If listPages Then
        If beyondCount > 0 Then
            pagerWords = arrowGlyph & " " & Phrase(UI_MORE_ITEMS, beyondCount)
            pagerInk = themeValue.OnSurfaceColor
        Else
            pagerWords = arrowGlyph
            pagerInk = themeValue.OnMutedColor
        End If
        pagerKey = PartsState(themeValue) & ":" & CStr(rowTop) & ":" & _
            pagerWords & ":" & CStr(resolvedSize) & ":" & CStr(ListSpanLeft()) & ":" & _
            CStr(ListSpanWidth())
        If pagerKey = appliedKey Then Exit Sub
        firstDraw = (LenB(appliedKey) = 0 Or appliedKey = "?")
        appliedKey = pagerKey
        Set pagerShape = EnsurePartShape( _
            hostSheet, partName, msoShapeRectangle)
        PlacePart pagerShape, ListSpanLeft(), rowTop, ListSpanWidth(), mHeight
        PaintPart pagerShape, themeValue.MutedColor, themeValue.BorderColor, 1
        StyleGlyphText pagerShape, pagerWords, pagerInk, _
            resolvedSize - 1, themeValue
        ShowPart pagerShape, msoTrue
        If firstDraw Then pagerShape.ZOrder msoBringToFront
    ElseIf LenB(appliedKey) > 0 Then
        appliedKey = vbNullString
        DropPart hostSheet, partName
    End If
End Sub

' A field without a cell anchor is a float field: its text lives in the
' component buffer, rendered on the shape itself, edited through the
' keyboard focus layer. Anchoring to a cell with At keeps the original
' cell-backed behavior.
Friend Function IsFloatField() As Boolean
    IsFloatField = ((mKind = KIND_INPUT Or mKind = KIND_COMBO) _
        And LenB(mAnchor) = 0)
End Function

Private Function FieldTextNow(ByVal hostSheet As Worksheet) As String
    Dim cell As Range

    If IsFloatField() Then
        FieldTextNow = mText
        Exit Function
    End If
    On Error Resume Next
    Set cell = InputCell(hostSheet)
    If Not cell Is Nothing Then FieldTextNow = ValueWords(cell.Value)
    On Error GoTo 0
End Function

' Whether a shortcut key can click the control now: shown, enabled, not
' busy, and a control a click acts on as a whole. A field counts only as a
' float field, and an image, label, or card only with a click to run.
Friend Function TakesShortcut() As Boolean
    If Not mVisible Or Not mEnabled Or mBusy Then Exit Function
    Select Case mKind
        Case KIND_BUTTON, KIND_TOGGLE, KIND_TICKBOX, KIND_EXPANDER, KIND_SELECT, KIND_DATE
            TakesShortcut = True
        Case KIND_INPUT, KIND_COMBO
            TakesShortcut = IsFloatField()
        Case KIND_IMAGE, KIND_LABEL, KIND_CARD
            TakesShortcut = ClickRunsSomething()
    End Select
End Function

' Whether a click on the control runs anything: OnClick, OnClickAsync, or
' NavigatesTo.
Private Function ClickRunsSomething() As Boolean
    ClickRunsSomething = LenB(mClickProc) > 0 Or LenB(mAsyncClickProc) > 0 _
        Or LenB(mNavTargetId) > 0
End Function

' Kinds that take keyboard focus: every interactive control, a text
' field only when it floats (a cell-backed one lives in the grid), and
' an image only when a click on it runs something, an OnClickAsync or a
' NavigatesTo as well as an OnClick.
Friend Function IsFocusable() As Boolean
    If Not mVisible Or Not mEnabled Or mBusy Then Exit Function
    If mKind = KIND_IMAGE Then
        IsFocusable = ClickRunsSomething()
    Else
        IsFocusable = IsInteractiveKind()
    End If
End Function

' A kind the user works: every control that answers the pointer and the
' keys, and a float field, as against a label, card, or other display.
Private Function IsInteractiveKind() As Boolean
    Select Case mKind
        Case KIND_BUTTON, KIND_TOGGLE, KIND_TICKBOX, KIND_RADIO, _
            KIND_STEPPER, KIND_SLIDEBAR, KIND_SELECT, KIND_CHECKLIST, _
            KIND_TRANSFER, KIND_TABS, KIND_DATE, KIND_TABLE, KIND_EXPANDER
            IsInteractiveKind = True
        Case KIND_INPUT, KIND_COMBO
            IsInteractiveKind = IsFloatField()
    End Select
End Function

Friend Function IsTabStop() As Boolean
    IsTabStop = IsFocusable() And mTabIndex >= 0
End Function

Friend Property Get TabPosition() As Long
    TabPosition = mTabIndex
End Property

' Takes keyboard focus. A float field focuses as an editor, opening a
' combo's list only when openList says so (a click does, Tab does
' not); any other control takes the keys and shows a focus ring.
Friend Sub TakeFocus(ByVal hostApp As ReDimUI, ByVal openList As Boolean)
    If ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then Exit Sub
    If IsFloatField() Then
        FocusField hostApp, openList
        Exit Sub
    End If
    mOffPressPending = False
    mTypeAhead = vbNullString
    If Not mKeyCursorSet Then
        mKeyRow = 1
        mKeyPanel = 0
        mKeyCursorSet = True
    End If
    ' The grid selection to watch is read once the control that had focus
    ' has committed, since its handlers may select a cell.
    ReDimUI.SetKeyboardFocus hostApp, Me
    mFieldSelAtFocus = CurrentSelectionKey()
    Touch
End Sub

' Gives keyboard focus up: a float field blurs, committing or
' reverting; any other control drops its ring and closes an open list.
Friend Sub LeaveFocus(ByVal hostApp As ReDimUI, ByVal keepEdits As Boolean)
    If IsFloatField() Then
        BlurField hostApp, keepEdits
        Exit Sub
    End If
    If Not ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then Exit Sub
    ReDimUI.ClearKeyboardFocus
    mSelectOpen = False
    mListHighlight = 0
    Touch
End Sub

' Keyboard focus that lands outside the visible window scrolls it into
' view, by rows and columns so the selection stays where it is.
Friend Sub ScrollIntoSight()
    Dim hostApp As ReDimUI
    Dim viewLeft As Double
    Dim viewTop As Double
    Dim viewWidth As Double
    Dim viewHeight As Double
    Dim mainShape As Shape
    Dim scrollTo As Long

    Set hostApp = OwnerApp
    On Error GoTo Done
    If Not hostApp.Sheet Is ActiveSheet Then Exit Sub
    hostApp.ResolveViewport viewLeft, viewTop, viewWidth, viewHeight
    Set mainShape = hostApp.Sheet.Shapes(ShapeName)
    ' Above or left of the window: align to the top or left edge. Below
    ' or right: scroll just far enough to show the far edge.
    If mTop < viewTop Then
        ActiveWindow.ScrollRow = mainShape.TopLeftCell.Row
    ElseIf mTop + mHeight > viewTop + viewHeight * 0.95 Then
        scrollTo = ActiveWindow.ScrollRow
        Do While hostApp.Sheet.Rows(scrollTo).Top + viewHeight * 0.95 _
            < mTop + mHeight And scrollTo < mainShape.TopLeftCell.Row
            scrollTo = scrollTo + 1
        Loop
        ActiveWindow.ScrollRow = scrollTo
    End If
    If mLeft < viewLeft Then
        ActiveWindow.ScrollColumn = mainShape.TopLeftCell.Column
    ElseIf mLeft + mWidth > viewLeft + viewWidth * 0.95 Then
        scrollTo = ActiveWindow.ScrollColumn
        Do While hostApp.Sheet.Columns(scrollTo).Left + viewWidth * 0.95 _
            < mLeft + mWidth And scrollTo < mainShape.TopLeftCell.Column
            scrollTo = scrollTo + 1
        Loop
        ActiveWindow.ScrollColumn = scrollTo
    End If
Done:
End Sub

Friend Sub FocusField(ByVal hostApp As ReDimUI, Optional ByVal openList As Boolean = True)
    If Not IsFloatField() Then Exit Sub
    mOffPressPending = False
    ' The control that had focus commits first, and its handlers may give
    ' this field new text or select a cell; what the field keeps as its
    ' text and selection at focus is read after that, where a stale read
    ' made Esc blank what the commit filled and a Tab on fire OnChange.
    ReDimUI.SetKeyboardFocus hostApp, Me
    mFieldTextAtFocus = mText
    mInputReported = mText
    mLiveWritten = mText
    mLiveDueMs = 0
    mErrorAtFocus = mValidationError
    mErrorLiveAtFocus = mValidationLive
    mFieldSelAtFocus = CurrentSelectionKey()
    mCaretPos = Len(mText)
    mSelAnchor = mCaretPos
    Set mUndoStack = Nothing
    Set mRedoStack = Nothing
    mLastEditKind = vbNullString
    mCaretOn = True
    mCaretAccumMs = 0
    If mKind = KIND_COMBO And openList Then OpenDropList hostApp.Sheet
    Touch
End Sub

' Focus given while another sheet was in front took that sheet's
' selection as the one to compare; the control's own sheet coming
' forward takes its selection instead, which a click elsewhere has not
' moved.
Friend Sub RebaseFocusSelection(ByVal hostSheet As Worksheet)
    If Left$(mFieldSelAtFocus, Len(hostSheet.Name) + 1) = hostSheet.Name & "!" Then Exit Sub
    mFieldSelAtFocus = CurrentSelectionKey()
End Sub

' The grid selection as a comparable key. A non-range selection (a shape)
' reads as the sentinel, so only real cell selections participate.
Private Function CurrentSelectionKey() As String
    On Error Resume Next
    CurrentSelectionKey = "?"
    CurrentSelectionKey = ActiveWindow.ActiveSheet.Name & "!" & _
        Selection.Address
    On Error GoTo 0
End Function

' Commit-blur keeps the text and fires events; revert-blur restores what
' was there when focus arrived and fires nothing.
Friend Sub BlurField(ByVal hostApp As ReDimUI, ByVal keepEdits As Boolean)
    Dim exactAt As Long

    If Not ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then Exit Sub
    ' Leaving the command palette cancels it: typed text never runs a
    ' command on the way out, and the palette hides once the blur is done.
    If mComponentId = PALETTE_FIELD_ID Then keepEdits = False
    ReDimUI.ClearKeyboardFocus
    mCaretOn = False
    mSelAnchor = mCaretPos
    If keepEdits Then
        ' A pending OnInput reports the final text before the commit.
        If mInputDueMs > 0 Then FireInput hostApp
        If mKind = KIND_COMBO Then
            ' A disabled item stays out of reach, as it does in the list.
            exactAt = ExactItemMatch(mText)
            If Not ItemPickable(exactAt) Then exactAt = 0
            If exactAt = 0 And mRestrictToItems And LenB(mText) > 0 Then
                ' A restricted combo takes the first item the text
                ' begins, or goes back to its text at focus.
                exactAt = PrefixItemMatch(mText)
                If exactAt = 0 Then
                    mText = mFieldTextAtFocus
                    exactAt = ExactItemMatch(mText)
                End If
            End If
            If exactAt > 0 Then
                mValue = exactAt
                mText = ItemAt(exactAt)
            Else
                mValue = 0
            End If
        End If
        RunValidation hostApp
        mLiveDueMs = 0
        If mText <> mFieldTextAtFocus Then
            WriteFieldKey hostApp, mText
            RunChangeHandler hostApp
        ElseIf mText <> mLiveWritten Then
            ' Typing written as it went, then undone, leaves the key as
            ' the field is.
            WriteFieldKey hostApp, mText
        End If
    Else
        ' The text, its check's verdict, and a combo's item go back to
        ' what they were when focus arrived. A waiting OnInput would tell
        ' of typing thrown away, so it does not run; one that told of the
        ' typing already hears of the text the field went back to, and a
        ' key written as the typing went takes that text back.
        mInputDueMs = 0
        mLiveDueMs = 0
        mText = mFieldTextAtFocus
        mValidationError = mErrorAtFocus
        mValidationLive = mErrorLiveAtFocus
        If mKind = KIND_COMBO Then mValue = ExactItemMatch(mText)
        If mText <> mInputReported Then FireInput hostApp
        If mText <> mLiveWritten Then WriteFieldKey hostApp, mText
    End If
    mSelectOpen = False
    Touch
    ' The palette's own field has let focus go by now, so closing the
    ' palette only hides it.
    If mComponentId = PALETTE_FIELD_ID Then hostApp.ClosePalette False
End Sub

Friend Sub HandleKey(ByVal hostApp As ReDimUI, ByVal keyText As String)
    Dim textBeforeKey As String
    Dim extendSelection As Boolean
    Dim pastedText As String

    If Not IsFloatField() Then
        ' A shortcut on the key goes first, as a menu accelerator does.
        If ReDimUI.DispatchCapturedChord(keyText) Then Exit Sub
        HandleControlKey hostApp, keyText
        Exit Sub
    End If
    If mCaretPos > Len(mText) Then mCaretPos = Len(mText)
    If mSelAnchor < 0 Or mSelAnchor > Len(mText) Then mSelAnchor = mCaretPos
    textBeforeKey = mText
    ' Shift-extended keys arrive as {SHIFTLEFT} and the like: the plain
    ' key's move, with the selection's anchor kept.
    If Left$(keyText, 6) = "{SHIFT" Then
        extendSelection = True
        keyText = "{" & Mid$(keyText, 7)
    End If
    Select Case keyText
        Case "{ENTER}"
            ' Single-line: Enter commits - except a combo with a
            ' highlighted option, which takes that option. Multi-line:
            ' Enter is a newline and committing moves to Tab,
            ' Ctrl+Enter, or clicking away.
            If mMultiLine Then
                InsertTyped "type", vbLf
            ElseIf mKind = KIND_COMBO And mSelectOpen _
                And mListHighlight >= 1 Then
                ' A keyboard pick commits exactly like a mouse pick,
                ' handlers included, and only when the value changes.
                If PickComboItem(hostApp, mListHighlight) Then
                    RunClickHandlers hostApp
                End If
                Exit Sub
            ElseIf mComponentId = PALETTE_FIELD_ID Then
                ' The palette runs its top match, and with none stays
                ' open; it never commits text or clicks the default
                ' button.
                Set mListMatches = BuildListMatches(hostApp.Sheet)
                If PickComboItem(hostApp, PickableNear(1, 1, mListMatches)) Then
                    RunClickHandlers hostApp
                End If
                Exit Sub
            Else
                ' Enter commits, then clicks the app's default button,
                ' unless the commit's own handlers put up a dialog: the key
                ' is spent, where it went on to click the dialog's OK.
                BlurField hostApp, True
                If Not hostApp.ModalUp Then hostApp.ClickDefaultButton
                Exit Sub
            End If
        Case "{TAB}", "{BACKTAB}"
            ' Tab takes a combo's suggestion, commits, and moves focus
            ' on; with no other control to move to, it commits and
            ' leaves. Tab leaves the palette as Esc does, giving the keys
            ' back to the control that had them, where it took the
            ' suggestion and moved on to the app's first control.
            If mComponentId = PALETTE_FIELD_ID Then
                hostApp.ClosePalette True
                Exit Sub
            End If
            If keyText = "{TAB}" Then
                If AcceptGhost(hostApp.Sheet) Then NoteFieldEdit hostApp
            End If
            If Not hostApp.MoveFocusFrom(mComponentId, keyText = "{TAB}") Then
                BlurField hostApp, True
            End If
            Exit Sub
        Case "{CTRLENTER}"
            BlurField hostApp, True
            Exit Sub
        Case "{ESC}"
            ' Esc closes an open list first, keeping focus and text;
            ' with the list closed it reverts the field to the text it
            ' had when focus arrived and leaves, firing nothing. The
            ' palette closes and gives the keys back to the control that
            ' had them, which the revert's close left without them.
            If mKind = KIND_COMBO And mSelectOpen Then
                CloseDropList
            ElseIf mComponentId = PALETTE_FIELD_ID Then
                hostApp.ClosePalette True
            Else
                BlurField hostApp, False
            End If
            Exit Sub
        Case "{ALTUP}"
            If mKind = KIND_COMBO And mSelectOpen Then CloseDropList
            Exit Sub
        Case "{ALTDOWN}", "{F4}"
            If mKind = KIND_COMBO And Not mSelectOpen Then
                OpenDropList hostApp.Sheet
            End If
        Case "{PGUP}", "{PGDN}"
            If mKind = KIND_COMBO Then
                ComboListNav hostApp, IIf(keyText = "{PGDN}", mListRows, -mListRows)
            End If
        Case "{BS}", "{DEL}", "{WORDBS}", "{WORDDEL}"
            ' Deletes take the selection when there is one; otherwise
            ' a character, or a word with Ctrl, before or after.
            If Not HasSelection() Then
                Select Case keyText
                    Case "{BS}"
                        mSelAnchor = mCaretPos - 1
                    Case "{DEL}"
                        mSelAnchor = mCaretPos + 1
                    Case "{WORDBS}"
                        mSelAnchor = WordStartBefore(mCaretPos)
                    Case Else
                        mSelAnchor = WordStartAfter(mCaretPos)
                End Select
                If mSelAnchor < 0 Then mSelAnchor = 0
                If mSelAnchor > Len(mText) Then mSelAnchor = Len(mText)
            End If
            If HasSelection() Then
                RecordUndo "delete"
                ReplaceSelection vbNullString
            End If
        Case "{LEFT}"
            If HasSelection() And Not extendSelection Then
                MoveCaretTo SelStart(), False
            Else
                MoveCaretTo mCaretPos - 1, extendSelection
            End If
        Case "{RIGHT}"
            ' Right at the end of a combo's text takes its suggestion.
            If HasSelection() And Not extendSelection Then
                MoveCaretTo SelStart() + SelLength(), False
            ElseIf extendSelection Then
                MoveCaretTo mCaretPos + 1, True
            ElseIf Not AcceptGhost(hostApp.Sheet) Then
                MoveCaretTo mCaretPos + 1, False
            End If
        Case "{WORDLEFT}"
            MoveCaretTo WordStartBefore(mCaretPos), extendSelection
        Case "{WORDRIGHT}"
            MoveCaretTo WordStartAfter(mCaretPos), extendSelection
        Case "{UP}", "{DOWN}"
            If mMultiLine Then
                MoveCaretLine IIf(keyText = "{UP}", -1, 1)
                MoveCaretTo mCaretPos, extendSelection
            ElseIf mKind = KIND_COMBO And Not extendSelection Then
                ComboListNav hostApp, IIf(keyText = "{UP}", -1, 1)
            End If
        Case "{HOME}", "{END}"
            MoveCaretLineEdge (keyText = "{END}")
            MoveCaretTo mCaretPos, extendSelection
        Case "{TEXTHOME}"
            MoveCaretTo 0, extendSelection
        Case "{TEXTEND}"
            MoveCaretTo Len(mText), extendSelection
        Case "{SELECTALL}"
            mSelAnchor = 0
            mCaretPos = Len(mText)
            mLastEditKind = vbNullString
        Case "{COPY}"
            If HasSelection() And Not mMasked Then
                WriteClipboardText Mid$(mText, SelStart() + 1, SelLength())
            End If
        Case "{CUT}"
            If HasSelection() And Not mMasked Then
                If WriteClipboardText(Mid$(mText, SelStart() + 1, SelLength())) Then
                    RecordUndo "cut"
                    ReplaceSelection vbNullString
                End If
            End If
        Case "{PASTE}"
            ' A copied cell brings a line break after its text, which is
            ' not the user's: an empty cell pasted a space.
            pastedText = ReadClipboardText()
            If Right$(pastedText, 2) = vbCrLf Then
                pastedText = Left$(pastedText, Len(pastedText) - 2)
            ElseIf Right$(pastedText, 1) = vbLf Then
                pastedText = Left$(pastedText, Len(pastedText) - 1)
            End If
            InsertTyped "paste", pastedText
        Case "{UNDO}"
            StepHistory True
        Case "{REDO}"
            StepHistory False
        Case "{APOS}", "{QUOTE}"
            InsertTyped "type", TypedKeyChar(keyText)
        Case Else
            ' Named keys a field has no use for are dropped, not typed.
            If Len(keyText) > 1 And Left$(keyText, 1) = "{" Then Exit Sub
            InsertTyped "type", keyText
    End Select
    mCaretOn = True
    mCaretAccumMs = 0
    If mText <> textBeforeKey Then NoteFieldEdit hostApp
    ' Live filtering, the payoff cells could never give: an edit leaves
    ' the pristine full list and re-filters by the new text, rewinding
    ' the window and dropping the keyboard highlight. Keys that change
    ' nothing reopen a closed list as it was.
    If mKind = KIND_COMBO Then
        If mText <> textBeforeKey Then
            OpenComboMatches
        ElseIf Not mSelectOpen Then
            OpenDropList hostApp.Sheet
        End If
    End If
    Touch
End Sub

' Up/Down walk the drop list: the highlight moves through the matches
' and the visible window follows it. Down on a closed list opens it.
Private Sub ComboListNav(ByVal hostApp As ReDimUI, ByVal rowDelta As Long)
    Dim matchCount As Long
    Dim currentItem As Long

    If Not mSelectOpen Then OpenDropList hostApp.Sheet
    Set mListMatches = BuildListMatches(hostApp.Sheet)
    matchCount = mListMatches.Count
    If matchCount = 0 Then Exit Sub
    If mListHighlight = 0 Then
        ' A pristine list walks on from the item the text names, which
        ' is also its row; otherwise the walk starts at the window's
        ' first visible row (after mouse paging, or on a first press).
        If mFilterPristine Then
            currentItem = ExactItemMatch(FieldTextNow(hostApp.Sheet))
        End If
        If currentItem > 0 Then
            mListHighlight = currentItem + rowDelta
        Else
            mListHighlight = mListOffset + 1
        End If
    Else
        mListHighlight = mListHighlight + rowDelta
    End If
    If mListHighlight < 1 Then mListHighlight = 1
    If mListHighlight > matchCount Then mListHighlight = matchCount
    ' The highlight passes over disabled items: on in the direction of
    ' the move, else back from the end it reached; with none to take, it
    ' goes, and Enter commits the text.
    mListHighlight = PickableNear(mListHighlight, IIf(rowDelta < 0, -1, 1), mListMatches)
    If mListHighlight = 0 Then Exit Sub
    If mListHighlight > mListOffset + mListRows Then
        mListOffset = mListHighlight - mListRows
    ElseIf mListHighlight <= mListOffset Then
        mListOffset = mListHighlight - 1
    End If
End Sub

Private Function HasSelection() As Boolean
    HasSelection = (mSelAnchor <> mCaretPos)
End Function

Private Function SelStart() As Long
    If mSelAnchor < mCaretPos Then
        SelStart = mSelAnchor
    Else
        SelStart = mCaretPos
    End If
End Function

Private Function SelLength() As Long
    SelLength = Abs(mCaretPos - mSelAnchor)
End Function

' Types or pastes over the selection as one undo step. Text the field
' admits none of, a letter in a Numeric field or anything past a full
' MaxLength, changes nothing, where it deleted the selection it was
' typed over and still cleared the redo.
Private Sub InsertTyped(ByVal editKind As String, ByVal givenText As String)
    If LenB(FieldAdmits(givenText, Left$(mText, SelStart()), _
        Mid$(mText, SelStart() + SelLength() + 1))) = 0 Then Exit Sub
    RecordUndo editKind
    ReplaceSelection givenText
End Sub

' Replaces the selection, or inserts at the caret when there is none,
' with what the field admits of the given text; the caret lands after
' it with nothing selected.
Private Sub ReplaceSelection(ByVal insertText As String)
    Dim keptBefore As String
    Dim keptAfter As String

    keptBefore = Left$(mText, SelStart())
    keptAfter = Mid$(mText, SelStart() + SelLength() + 1)
    insertText = FieldAdmits(insertText, keptBefore, keptAfter)
    mText = keptBefore & insertText & keptAfter
    mCaretPos = Len(keptBefore) + Len(insertText)
    mSelAnchor = mCaretPos
End Sub

' A field's line breaks are LF alone; text from code, state, or the
' clipboard can bring CR or CRLF, which the caret and line moves do not
' count as breaks.
Private Function LfBreaks(ByVal givenText As String) As String
    LfBreaks = Replace(Replace(givenText, vbCrLf, vbLf), vbCr, vbLf)
End Function

' Text as a float field holds it, however it arrives: CR and CRLF as line
' breaks, and on a single-line field, which cannot show one, breaks and
' tabs as spaces.
Private Function HeldFieldText(ByVal givenText As String) As String
    HeldFieldText = LfBreaks(givenText)
    If Not mMultiLine Then
        HeldFieldText = Replace(Replace(HeldFieldText, vbLf, " "), vbTab, " ")
    End If
End Function

' What a field takes of typed or pasted text, given the text around
' the insertion: CR and CRLF become line breaks, a single-line field
' turns breaks and tabs into spaces, Numeric keeps what a number can
' hold, and MaxLength cuts what does not fit.
Private Function FieldAdmits( _
    ByVal givenText As String, _
    ByVal keptBefore As String, _
    ByVal keptAfter As String _
) As String
    Dim room As Long
    givenText = HeldFieldText(givenText)
    If mNumeric Then givenText = NumericAdmits(givenText, keptBefore, keptAfter)
    If mMaxLength > 0 Then
        room = mMaxLength - Len(keptBefore) - Len(keptAfter)
        If room < 0 Then room = 0
        If Len(givenText) > room Then givenText = Left$(givenText, room)
    End If
    FieldAdmits = givenText
End Function

' The decimal separator Excel types: its own when set apart from the
' system's, else the system's.
Private Function DecimalMark() As String
    If Application.UseSystemSeparators Then
        DecimalMark = Application.International(xlDecimalSeparator)
    Else
        DecimalMark = Application.DecimalSeparator
    End If
End Function

' Numeric's filter: digits, one decimal separator (either . or , types
' the locale's), and a minus only at the very start.
Private Function NumericAdmits( _
    ByVal givenText As String, _
    ByVal keptBefore As String, _
    ByVal keptAfter As String _
) As String
    Dim separatorChar As String
    Dim hasSeparator As Boolean
    Dim idx As Long
    Dim oneChar As String

    separatorChar = DecimalMark()
    hasSeparator = InStr(keptBefore & keptAfter, separatorChar) > 0
    For idx = 1 To Len(givenText)
        oneChar = Mid$(givenText, idx, 1)
        If oneChar Like "#" Then
            NumericAdmits = NumericAdmits & oneChar
        ElseIf mNumericDecimal And Not hasSeparator _
            And (oneChar = "." Or oneChar = "," Or oneChar = separatorChar) Then
            NumericAdmits = NumericAdmits & separatorChar
            hasSeparator = True
        ElseIf mNumericNegative And oneChar = "-" And LenB(keptBefore) = 0 _
            And LenB(NumericAdmits) = 0 And Left$(keptAfter, 1) <> "-" Then
            NumericAdmits = "-"
        End If
    Next idx
End Function

' Moves the caret. Extending keeps the selection's anchor; otherwise
' the selection collapses onto the caret. Either ends a typing run.
Private Sub MoveCaretTo(ByVal newPos As Long, ByVal extendSelection As Boolean)
    If newPos < 0 Then newPos = 0
    If newPos > Len(mText) Then newPos = Len(mText)
    mCaretPos = newPos
    If Not extendSelection Then mSelAnchor = newPos
    mLastEditKind = vbNullString
End Sub

' Undo steps: a run of typing is one step until a second's pause or any
' other kind of edit; each delete, cut, or paste is a step of its own.
' The history holds a hundred steps and a new edit clears the redo.
Private Sub RecordUndo(ByVal editKind As String)
    Dim nowMs As LongLong

    nowMs = GetTickCount64()
    If editKind <> "type" Or mLastEditKind <> "type" _
        Or nowMs - mLastEditMs > 1000 Then
        If mUndoStack Is Nothing Then Set mUndoStack = New Collection
        mUndoStack.Add Array(mText, mCaretPos, mSelAnchor)
        If mUndoStack.Count > 100 Then mUndoStack.Remove 1
        Set mRedoStack = New Collection
    End If
    mLastEditKind = editKind
    mLastEditMs = nowMs
End Sub

' Undo (backward) or redo: the current state goes on the other stack.
Private Sub StepHistory(ByVal undoing As Boolean)
    Dim fromStack As Collection
    Dim toStack As Collection
    Dim snapshot As Variant

    If mUndoStack Is Nothing Then Set mUndoStack = New Collection
    If mRedoStack Is Nothing Then Set mRedoStack = New Collection
    If undoing Then
        Set fromStack = mUndoStack
        Set toStack = mRedoStack
    Else
        Set fromStack = mRedoStack
        Set toStack = mUndoStack
    End If
    If fromStack.Count = 0 Then Exit Sub
    toStack.Add Array(mText, mCaretPos, mSelAnchor)
    snapshot = fromStack.Item(fromStack.Count)
    fromStack.Remove fromStack.Count
    mText = snapshot(0)
    mCaretPos = snapshot(1)
    mSelAnchor = snapshot(2)
    mLastEditKind = vbNullString
End Sub

' AscW reads U+8000 and up as negative, so it is masked to a code point:
' CJK and Hangul text would otherwise break a word at every character.
Private Function IsWordChar(ByVal oneChar As String) As Boolean
    If LenB(oneChar) = 0 Then Exit Function
    IsWordChar = (oneChar Like "[A-Za-z0-9_]") Or (AscW(oneChar) And &HFFFF&) > 127
End Function

' Ctrl+Left: back over spaces and punctuation, then over the word
' before them, to where that word starts.
Private Function WordStartBefore(ByVal fromPos As Long) As Long
    Dim pos As Long

    pos = fromPos
    Do While pos > 0
        If IsWordChar(Mid$(mText, pos, 1)) Then Exit Do
        pos = pos - 1
    Loop
    Do While pos > 0
        If Not IsWordChar(Mid$(mText, pos, 1)) Then Exit Do
        pos = pos - 1
    Loop
    WordStartBefore = pos
End Function

' Ctrl+Right: over the rest of the word, then over the spaces after
' it, to where the next word starts, as Windows moves.
Private Function WordStartAfter(ByVal fromPos As Long) As Long
    Dim pos As Long

    pos = fromPos
    Do While pos < Len(mText)
        If Not IsWordChar(Mid$(mText, pos + 1, 1)) Then Exit Do
        pos = pos + 1
    Loop
    Do While pos < Len(mText)
        If IsWordChar(Mid$(mText, pos + 1, 1)) Then Exit Do
        pos = pos + 1
    Loop
    WordStartAfter = pos
End Function

' Unicode text on the clipboard, or "" when it holds none or is busy.
' The clipboard is shared, and another program can hold it open for a
' moment: opening retries for about a tenth of a second before a copy,
' cut, or paste gives up.
Private Function ClaimClipboard() As Boolean
    Dim attemptNo As Long

    For attemptNo = 1 To 10
        If OpenClipboard(0) <> 0 Then
            ClaimClipboard = True
            Exit Function
        End If
        Sleep 10
    Next attemptNo
End Function

Private Function ReadClipboardText() As String
    Dim memoryHandle As LongPtr
    Dim textAddress As LongPtr
    Dim charCount As Long

    If IsClipboardFormatAvailable(CF_UNICODETEXT) = 0 Then Exit Function
    If Not ClaimClipboard() Then Exit Function
    memoryHandle = GetClipboardData(CF_UNICODETEXT)
    If memoryHandle <> 0 Then
        textAddress = GlobalLock(memoryHandle)
        If textAddress <> 0 Then
            charCount = lstrlenW(textAddress)
            If charCount > 0 Then
                ReadClipboardText = String$(charCount, vbNullChar)
                CopyMemory StrPtr(ReadClipboardText), textAddress, charCount * 2
            End If
            GlobalUnlock memoryHandle
        End If
    End If
    CloseClipboard
End Function

' Puts Unicode text on the clipboard. True when it landed.
Private Function WriteClipboardText(ByVal copiedText As String) As Boolean
    Dim memoryHandle As LongPtr
    Dim textAddress As LongPtr
    Dim byteCount As LongPtr

    If Not ClaimClipboard() Then Exit Function
    EmptyClipboard
    byteCount = (Len(copiedText) + 1) * 2
    memoryHandle = GlobalAlloc(GMEM_MOVEABLE_ZEROED, byteCount)
    If memoryHandle <> 0 Then
        textAddress = GlobalLock(memoryHandle)
        If textAddress <> 0 Then
            If Len(copiedText) > 0 Then
                CopyMemory textAddress, StrPtr(copiedText), byteCount - 2
            End If
            GlobalUnlock memoryHandle
            If SetClipboardData(CF_UNICODETEXT, memoryHandle) <> 0 Then
                WriteClipboardText = True
            Else
                GlobalFree memoryHandle
            End If
        Else
            GlobalFree memoryHandle
        End If
    End If
    CloseClipboard
End Function

' The caret's hard-line index and column, walking newline characters up
' to the caret. Vertical moves work in hard lines: a wrapped visual line
' counts as one, which keeps the model honest and the math exact.
Private Sub CaretLineCol(ByRef lineIndex As Long, ByRef lineStart As Long, _
    ByRef caretColumn As Long)
    Dim probe As Long

    lineIndex = 0
    lineStart = 0
    For probe = 1 To mCaretPos
        If Mid$(mText, probe, 1) = vbLf Then
            lineIndex = lineIndex + 1
            lineStart = probe
        End If
    Next probe
    caretColumn = mCaretPos - lineStart
End Sub

Private Sub MoveCaretLine(ByVal lineDelta As Long)
    Dim hardLines() As String
    Dim lineIndex As Long
    Dim lineStart As Long
    Dim caretColumn As Long
    Dim targetLine As Long
    Dim newPos As Long
    Dim walk As Long

    hardLines = Split(mText, vbLf)
    ' One line, or none in an empty field, has no other to move to.
    If UBound(hardLines) < 1 Then Exit Sub
    CaretLineCol lineIndex, lineStart, caretColumn
    targetLine = lineIndex + lineDelta
    If targetLine < 0 Then targetLine = 0
    If targetLine > UBound(hardLines) Then targetLine = UBound(hardLines)
    If targetLine = lineIndex Then Exit Sub
    If caretColumn > Len(hardLines(targetLine)) Then
        caretColumn = Len(hardLines(targetLine))
    End If
    newPos = 0
    For walk = 0 To targetLine - 1
        newPos = newPos + Len(hardLines(walk)) + 1
    Next walk
    mCaretPos = newPos + caretColumn
End Sub

' Home and End: the caret goes to the start of its line, just past the
' break before it, or to its end, just short of the break after it.
Private Sub MoveCaretLineEdge(ByVal toEnd As Boolean)
    Dim lineBreak As Long

    mCaretPos = InStrRev(Left$(mText, mCaretPos), vbLf)
    If Not toEnd Then Exit Sub
    lineBreak = InStr(mCaretPos + 1, mText, vbLf)
    If lineBreak = 0 Then
        mCaretPos = Len(mText)
    Else
        mCaretPos = lineBreak - 1
    End If
End Sub

' Outside-press blur for whichever control holds keyboard focus,
' watched by the same pump frames as slider drags.
' Two independent signals, because neither alone covers everything:
' - The selection moved since focus: a cell was clicked or arrowed to.
'   The press itself can be invisible to polling (the grid's selection
'   mouse loop holds WM_TIMER until the button is back up), but the
'   selection it leaves behind is durable state the next frame sees.
'   Event-free, so it works even when a host disables application
'   events, and it runs in proven tick context.
' - A press edge lands off the control: shapes, chrome, other windows -
'   clicks that never touch the selection.
Friend Sub TickFocusWatch( _
    ByVal hostApp As ReDimUI, _
    ByVal pressEdge As Boolean, _
    ByVal pollSelection As Boolean, _
    ByVal buttonDown As Boolean _
)
    If Not ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then Exit Sub
    ' A modal's buttons keep focus until the dialog closes; the palette
    ' closes at a press elsewhere, as a field would lose focus.
    If IsDialogPart(mComponentId) Then Exit Sub
    ' The selection compare costs three COM reads, so it rides the work
    ' cadence; a 50 ms commit latency is imperceptible. The press edge
    ' stays at frame rate.
    If pollSelection Then
        If CurrentSelectionKey() <> mFieldSelAtFocus Then
            LeaveFocus hostApp, True
            Exit Sub
        End If
    End If
    If PressedOffUntilRelease(pressEdge, buttonDown, mOffPressPending, mOffPressUpMs) Then
        LeaveFocus hostApp, True
    End If
End Sub

' A press off the control ends its focus or closes its list once the
' button is back up and no click has landed on the control meanwhile.
' Deciding at the press closed a list under a click on its own pager
' whenever the pointer read landed just off the list, and Excel delivers
' that click only on the release. An edge that comes with the button
' already up, as the test seam's does, counts at once. The focus watch and
' the list watch each pass their own pending press.
Private Function PressedOffUntilRelease( _
    ByVal pressEdge As Boolean, _
    ByVal buttonDown As Boolean, _
    ByRef pressPending As Boolean, _
    ByRef pressUpMs As LongLong _
) As Boolean
    If pressEdge Then
        If CursorOverField() Then
            pressPending = False
        ElseIf buttonDown Then
            pressPending = True
            pressUpMs = 0
        Else
            pressPending = False
            PressedOffUntilRelease = True
            Exit Function
        End If
    End If
    If Not pressPending Or buttonDown Then Exit Function
    If pressUpMs = 0 Then pressUpMs = GetTickCount64()
    If GetTickCount64() - pressUpMs < OFF_PRESS_GRACE_MS Then Exit Function
    pressPending = False
    PressedOffUntilRelease = True
End Function

' A click on the control itself: whatever press came before it was on
' the control, however the pointer read.
Friend Sub CancelOffPress()
    mOffPressPending = False
    mListPressPending = False
End Sub

' An open list that no field watch covers (a SelectBox, or a cell-backed
' combo's suggestions) closes the way a native drop-down does: on a press
' off its face and rows, or when the grid selection moves. The first frame
' records the selection, since a cell combo opens from an edit whose Enter
' moves the selection right after.
Friend Function NeedsListWatch() As Boolean
    If Not mSelectOpen Or Not mVisible Then Exit Function
    NeedsListWatch = (mKind = KIND_SELECT Or mKind = KIND_DATE) _
        Or (mKind = KIND_COMBO And Not IsFloatField())
End Function

Friend Sub TickListWatch( _
    ByVal pressEdge As Boolean, _
    ByVal pollSelection As Boolean, _
    ByVal buttonDown As Boolean _
)
    If Not NeedsListWatch() Then Exit Sub
    If pollSelection Then
        If LenB(mListSelAtOpen) = 0 Then
            mListSelAtOpen = CurrentSelectionKey()
        ElseIf CurrentSelectionKey() <> mListSelAtOpen Then
            CloseDropList
            Exit Sub
        End If
    End If
    If PressedOffUntilRelease(pressEdge, buttonDown, mListPressPending, mListPressUpMs) Then
        CloseDropList
    End If
End Sub

' True when the next apply draws or deletes a whole drop list or calendar:
' its open state changed since it was last drawn.
Friend Property Get DrawsManyParts() As Boolean
    Dim calendarDrawn As Boolean

    Select Case mKind
        Case KIND_SELECT, KIND_COMBO
            DrawsManyParts = (mSelectOpen <> _
                (mAppliedOptionCount > 0 Or LenB(mAppliedEmptyRowSig) > 0))
        Case KIND_DATE
            On Error Resume Next
            calendarDrawn = (LenB(mAppliedRowStates(1)) > 0)
            On Error GoTo 0
            DrawsManyParts = (mSelectOpen <> calendarDrawn)
    End Select
End Property

' Closes an open list without picking anything.
Friend Sub CloseDropList()
    If Not mSelectOpen Then Exit Sub
    mSelectOpen = False
    mListHighlight = 0
    Touch
End Sub

' Every path that opens the list: the app's other lists close, the list
' picks its side, the watch starts over, and the pump runs so the watch
' sees presses elsewhere. A date picker ticks only while its calendar is
' open, so it joins the app's ticking controls here.
Private Sub NoteListOpened()
    mListSelAtOpen = vbNullString
    mListPressPending = False
    mListWidth = 0
    mListFlipped = ListOpensUpward()
    OwnerApp.CloseListsExcept mComponentId
    If mKind = KIND_DATE Then OwnerApp.TickablesChanged
    ReDimUI.RequestPump
End Sub

Private Function CursorOverField() As Boolean
    Dim pointsX As Double
    Dim pointsY As Double

    If Not PointerPoints(pointsX, pointsY) Then Exit Function
    ' The open option list counts as part of the field.
    CursorOverField = ListAreaHolds(pointsX, pointsY)
End Function

' Item indexes whose text contains the filter, case-insensitively; every
' index when the filter is empty.
Private Function FilterItems(ByVal filterText As String) As Collection
    Dim idx As Long

    Set FilterItems = New Collection
    If mItems Is Nothing Then Exit Function
    If mItems.Count = 0 Then Exit Function
    EnsureItemTexts
    If LenB(filterText) = 0 Then
        For idx = 1 To mItems.Count
            FilterItems.Add idx
        Next idx
    Else
        For idx = 1 To mItems.Count
            If InStr(1, mItemTexts(idx), filterText, vbTextCompare) > 0 Then
                FilterItems.Add idx
            End If
        Next idx
    End If
End Function

' The first item that can be picked and begins with the text, in any
' case.
Private Function PrefixItemMatch(ByVal candidate As String) As Long
    Dim idx As Long

    If LenB(candidate) = 0 Then Exit Function
    If mItems Is Nothing Then Exit Function
    If mItems.Count = 0 Then Exit Function
    EnsureItemTexts
    For idx = 1 To mItems.Count
        If StrComp(Left$(mItemTexts(idx), Len(candidate)), candidate, _
            vbTextCompare) = 0 Then
            If ItemPickable(idx) Then
                PrefixItemMatch = idx
                Exit Function
            End If
        End If
    Next idx
End Function

' A combo filtering its list suggests the first item that begins with
' the typed text, unless an item is that text already: the rest of it
' shows after the caret in muted ink, and Right at the end or Tab takes
' it.
Private Function GhostItem(ByVal hostSheet As Worksheet) As Long
    Dim matchEntry As Variant
    Dim itemText As String
    Dim typedLength As Long

    If mKind <> KIND_COMBO Then Exit Function
    If Not mSelectOpen Or mFilterPristine Then Exit Function
    typedLength = Len(mText)
    If typedLength = 0 Or mCaretPos <> typedLength Then Exit Function
    If HasSelection() Then Exit Function
    Set mListMatches = BuildListMatches(hostSheet)
    For Each matchEntry In mListMatches
        itemText = ItemAt(CLng(matchEntry))
        If Len(itemText) = typedLength Then
            If StrComp(itemText, mText, vbTextCompare) = 0 Then
                GhostItem = 0
                Exit Function
            End If
        ElseIf GhostItem = 0 And Len(itemText) > typedLength _
            And ItemPickable(CLng(matchEntry)) Then
            If StrComp(Left$(itemText, typedLength), mText, vbTextCompare) = 0 Then
                GhostItem = CLng(matchEntry)
            End If
        End If
    Next matchEntry
End Function

Private Function GhostRest(ByVal hostSheet As Worksheet) As String
    Dim ghostAt As Long

    ghostAt = GhostItem(hostSheet)
    If ghostAt > 0 Then GhostRest = Mid$(ItemAt(ghostAt), Len(mText) + 1)
End Function

' Takes the suggested item whole, in the item's own spelling.
Private Function AcceptGhost(ByVal hostSheet As Worksheet) As Boolean
    Dim ghostAt As Long

    ghostAt = GhostItem(hostSheet)
    If ghostAt = 0 Then Exit Function
    RecordUndo "complete"
    mSelAnchor = 0
    mCaretPos = Len(mText)
    ReplaceSelection ItemAt(ghostAt)
    AcceptGhost = True
End Function

Private Function ExactItemMatch(ByVal candidate As String) As Long
    Dim idx As Long

    If mItems Is Nothing Then Exit Function
    If mItems.Count = 0 Then Exit Function
    EnsureItemTexts
    For idx = 1 To mItems.Count
        If StrComp(mItemTexts(idx), candidate, vbTextCompare) = 0 Then
            ExactItemMatch = idx
            Exit Function
        End If
    Next idx
End Function

' An option pick writes the text (a cell-backed combo's cell without
' re-entering SheetChange), takes the item as the selection, and closes
' the list. Like the field's other commit paths it writes WritesTo state
' only when the value changed, and it returns whether it did, so callers
' run handlers for real changes only. The value a pick replaces is what a
' focused float field held when focus arrived, since text typed to filter
' the list was never a value; otherwise it is the field's current text.
Friend Function PickComboItem( _
    ByVal hostApp As ReDimUI, _
    ByVal matchRow As Long _
) As Boolean
    Dim itemIndex As Long
    Dim priorEvents As Boolean
    Dim picked As String
    Dim replacedText As String
    Dim cell As Range

    If mListMatches Is Nothing Then Exit Function
    If matchRow < 1 Or matchRow > mListMatches.Count Then Exit Function
    itemIndex = CLng(mListMatches.Item(matchRow))
    ' A disabled item is shown, muted, and never taken.
    If Not ItemPickable(itemIndex) Then Exit Function
    picked = ItemAt(itemIndex)
    replacedText = FieldTextNow(hostApp.Sheet)
    If IsFloatField() Then
        If ReDimUI.IsComponentFocused(hostApp.AppId, mComponentId) Then
            replacedText = mFieldTextAtFocus
            ReDimUI.ClearKeyboardFocus
            mCaretOn = False
        End If
        ' The pick writes the key; a live write still waiting would only
        ' write it again.
        mLiveDueMs = 0
        mText = picked
        ' A pick commits as a blur does: an OnInput still waiting reports
        ' the picked text, and the checks run on it.
        If mInputDueMs > 0 Then FireInput hostApp
        RunValidation hostApp
    Else
        priorEvents = Application.EnableEvents
        Application.EnableEvents = False
        On Error Resume Next
        Set cell = InputCell(hostApp.Sheet)
        If Not cell Is Nothing Then WriteCellWords cell, picked
        On Error GoTo 0
        Application.EnableEvents = priorEvents
    End If
    mValue = itemIndex
    mSelectOpen = False
    PickComboItem = (picked <> replacedText)
    If PickComboItem And LenB(mWritesToKey) > 0 Then
        WriteOwnKey hostApp, ItemStateValue(picked)
    End If
    Touch
End Function

' A cell-backed field's cell is the field. Shown, it takes the field's
' look and is unlocked, so ProtectSurface keeps it editable. Hidden, as a
' tab not shown hides it, it takes the canvas's look with its words
' hidden by the ";;;" number format, and is locked, so a protected
' surface takes no typing there; its own number format comes back with it.
Private Sub ApplyInputCell( _
    ByVal hostSheet As Worksheet, _
    ByVal themeValue As ReDimUI _
)
    Dim cell As Range
    Dim cellLook As String

    cellLook = CStr(mVisible) & ":" & CStr(themeValue.SurfaceColor) & ":" & _
        CStr(themeValue.CanvasColor)
    If mAppliedValid And mAppliedCellLook = cellLook Then Exit Sub
    Set cell = InputCell(hostSheet)
    If mVisible Then
        cell.Font.Name = themeValue.FontName
        cell.Font.Size = themeValue.BaseFontSize
        cell.Font.Color = themeValue.OnSurfaceColor
        cell.Interior.Color = themeValue.SurfaceColor
        cell.HorizontalAlignment = xlLeft
        If mCellWordsHidden Then
            cell.NumberFormat = mCellFormatBeforeHide
            mCellWordsHidden = False
        End If
        cell.Locked = False
    Else
        If Not mCellWordsHidden Then
            mCellFormatBeforeHide = cell.NumberFormat
            mCellWordsHidden = True
        End If
        cell.NumberFormat = ";;;"
        If OwnerApp.CanvasPainted Then
            cell.Interior.Color = themeValue.CanvasColor
        Else
            cell.Interior.ColorIndex = xlColorIndexNone
        End If
        cell.Locked = True
    End If
    mAppliedCellLook = cellLook
End Sub

Friend Sub UnlockInputCell(ByVal hostSheet As Worksheet)
    Dim cell As Range

    If mKind <> KIND_INPUT And mKind <> KIND_COMBO Then Exit Sub
    If LenB(mAnchor) = 0 Then Exit Sub
    ' A hidden field's cell stays locked, out of the typing's way.
    If Not mVisible Then Exit Sub
    On Error Resume Next
    Set cell = InputCell(hostSheet)
    If Not cell Is Nothing Then cell.Locked = False
    On Error GoTo 0
End Sub

Friend Sub DeleteOwnShapes(ByVal hostSheet As Worksheet)
    ' Kinds drawn as a single shape delete it by name. Composite kinds
    ' delete the main shape and every part by prefix in one pass, where
    ' guessing each part name cost a failed lookup per guess.
    If HasParts() Then
        DeleteShapesNamed hostSheet, ShapeName & PART_SEPARATOR, ShapeName
    Else
        On Error Resume Next
        hostSheet.Shapes(ShapeName).Delete
        On Error GoTo 0
        ' Its tooltip, the one part such a control can have, goes with it.
        If LenB(mTooltip) > 0 Or LenB(mShortcut) > 0 Or LenB(mDisabledReason) > 0 Then
            DropPart hostSheet, "tt"
        End If
    End If
    mAppliedOptionCount = 0
    ForgetPartSignatures
End Sub

' Whether the control may have parts beside its main shape: every
' composite kind, and a label, card, or spinner that drew a caption, a
' hint or message, or a badge.
Private Function HasParts() As Boolean
    Select Case mKind
        Case KIND_LABEL, KIND_CARD, KIND_SPINNER, KIND_OVERLAY
            HasParts = LenB(mAppliedCaptionSig) > 0 Or LenB(mAppliedHintSig) > 0 _
                Or LenB(mAppliedMessageSig) > 0 Or LenB(mAppliedBadgeSig) > 0
        Case Else
            HasParts = True
    End Select
End Function

' Deletes every shape on the sheet whose name starts with namePrefix, or
' equals exactName when one is given, through one ShapeRange call; a
' shape that refuses falls back to a delete of its own.
Private Sub DeleteShapesNamed( _
    ByVal hostSheet As Worksheet, _
    ByVal namePrefix As String, _
    ByVal exactName As String _
)
    Dim candidateShape As Shape
    Dim doomedNames() As String
    Dim doomedCount As Long
    Dim idx As Long
    Dim shapeLabel As String

    If hostSheet.Shapes.Count = 0 Then Exit Sub
    ReDim doomedNames(1 To hostSheet.Shapes.Count)
    For Each candidateShape In hostSheet.Shapes
        shapeLabel = candidateShape.Name
        If StrComp(Left$(shapeLabel, Len(namePrefix)), namePrefix, vbTextCompare) = 0 _
            Or (LenB(exactName) > 0 And StrComp(shapeLabel, exactName, vbTextCompare) = 0) Then
            doomedCount = doomedCount + 1
            doomedNames(doomedCount) = shapeLabel
        End If
    Next candidateShape
    If doomedCount = 0 Then Exit Sub
    ReDim Preserve doomedNames(1 To doomedCount)
    On Error Resume Next
    Err.Clear
    hostSheet.Shapes.Range(doomedNames).Delete
    If Err.Number <> 0 Then
        Err.Clear
        For idx = 1 To doomedCount
            hostSheet.Shapes(doomedNames(idx)).Delete
        Next idx
    End If
    Err.Clear
    On Error GoTo 0
End Sub

' Asked of every ticking control each frame, one kind at a time: VBA
' evaluates every term of an Or, so a single expression asked Windows
' about motion and the factory about focus for each control each frame.
Friend Function NeedsAnimation() As Boolean
    Select Case mKind
        Case KIND_SPINNER
            NeedsAnimation = mVisible
        Case KIND_SKELETON
            ' Motion reduced mid-pulse takes one more frame, to settle on
            ' the flat fill rather than freeze partway to the surface.
            If mVisible Then
                NeedsAnimation = Not ReDimUI.MotionReduced Or mAppliedPulseStep <> 0
            End If
        Case KIND_TOAST
            NeedsAnimation = (mSlideRemaining > 0 Or mToastExiting)
        Case KIND_TOGGLE, KIND_TABS
            NeedsAnimation = (LenB(mGlidePart) > 0)
        Case KIND_INPUT, KIND_COMBO
            If IsFloatField() Then
                NeedsAnimation = ReDimUI.IsComponentFocused(mOwnerAppId, mComponentId)
            End If
    End Select
End Function

' Animation bypasses the diff cache: rotation and the toast slide are
' transient visual state, not declared props. Both are time-based so the
' frame rate changes smoothness, never speed: the spinner turns at 600
' degrees per second and the slide decays with a 50 ms half-life factor.
Friend Sub TickAnimation(ByVal hostSheet As Worksheet, ByVal elapsedMs As Long)
    Dim blinkMs As Long

    If Not NeedsAnimation() Then Exit Sub
    On Error Resume Next
    Select Case mKind
        Case KIND_TOGGLE, KIND_TABS
            If LenB(mGlidePart) > 0 Then TickGlide hostSheet, elapsedMs
        Case KIND_SKELETON
            ' The pulse repaints only when its step changes.
            mPulseMs = mPulseMs + elapsedMs
            If PulseStep() <> mAppliedPulseStep Then Touch
        Case KIND_SPINNER
            ' Re-pin the frame after every rotation write. Probing never
            ' caught rotation moving the frame at the object-model level,
            ' but a spinner was observed walking down-right during long
            ' multi-feed runs in interactive use; if the frame ever
            ' deviates, this snaps it back the same frame, and the
            ' corrective write forces a repaint at the true rect.
            With hostSheet.Shapes(ShapeName)
                .IncrementRotation elapsedMs * 0.6
                If Abs(.Left - mLeft) > 0.01 Then .Left = mLeft
                If Abs(.Top - mTop) > 0.01 Then .Top = mTop
            End With
        Case KIND_TOAST
            mSlideRemaining = mSlideRemaining * (0.55 ^ (elapsedMs / 50#))
            If mSlideRemaining < 0.75 Then mSlideRemaining = 0
            hostSheet.Shapes(ShapeName).Top = mTop + mSlideRemaining
            If mToastExiting And mExitRemaining > 0 Then
                mExitRemaining = mExitRemaining - elapsedMs / 180#
                If mExitRemaining < 0 Then mExitRemaining = 0
                With hostSheet.Shapes(ShapeName)
                    .Fill.Transparency = 1 - mExitRemaining
                    .Line.Transparency = 1 - mExitRemaining
                    .TextFrame2.TextRange.Font.Fill.Transparency = _
                        1 - mExitRemaining
                End With
            End If
            TrackToastParts hostSheet
        Case KIND_INPUT, KIND_COMBO
            If mInputDueMs > 0 Then
                If GetTickCount64() >= mInputDueMs Then FireInput OwnerApp
            End If
            If mLiveDueMs > 0 Then
                If GetTickCount64() >= mLiveDueMs Then WriteLive OwnerApp
            End If
            ' Insertion bar blink for the focused float field, at the
            ' Windows rate; a caret set not to blink stays on.
            blinkMs = ReDimUI.CaretBlinkMs
            If blinkMs > 0 Then
                mCaretAccumMs = mCaretAccumMs + elapsedMs
                If mCaretAccumMs >= blinkMs Then
                    mCaretAccumMs = 0
                    mCaretOn = Not mCaretOn
                    Touch
                End If
            ElseIf Not mCaretOn Then
                mCaretOn = True
                Touch
            End If
    End Select
    On Error GoTo 0
End Sub

' =====================================================================
' Async ops
' =====================================================================

Friend Sub ConfigureAsyncOp(ByVal ownerAppId As String, ByVal opId As String)
    mRole = ROLE_ASYNC_OP
    mOwnerAppId = ownerAppId
    mComponentId = opId
    Set mOpDisableIds = New Collection
End Sub

' Idempotent per-click configuration for the OnClickAsync path.
Friend Sub ConfigureClickOp( _
    ByVal handlerProc As String, _
    ByVal targetComponentId As String _
)
    RequireRole ROLE_ASYNC_OP, "ConfigureClickOp"
    mOpRunsProc = handlerProc
    mOpSenderId = targetComponentId
    Set mOpTask = Nothing
    Set mOpDisableIds = New Collection
    mOpDisableIds.Add targetComponentId
End Sub

Public Function RunsProc(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_ASYNC_OP, "RunsProc"
    RequireNotRunning "RunsProc"
    mOpRunsProc = handlerProc
    Set mOpTask = Nothing
    Set RunsProc = Me
End Function

Public Function RunsTask(ByVal taskValue As ROneCOne) As ReDimUI
    RequireRole ROLE_ASYNC_OP, "RunsTask"
    RequireNotRunning "RunsTask"
    If taskValue Is Nothing Then
        RaiseError ERROR_INVALID_ARGUMENT, "RunsTask", "RunsTask requires a task."
    End If
    Set mOpTask = taskValue
    mOpRunsProc = vbNullString
    Set RunsTask = Me
End Function

Public Function WithCancellation() As ReDimUI
    RequireRole ROLE_ASYNC_OP, "WithCancellation"
    RequireNotRunning "WithCancellation"
    Set mOpCts = ROneCOne.CancellationTokenSource
    Set WithCancellation = Me
End Function

' The token to pass into task factories built outside the op, so CancelAsync
' reaches work created with RunsTask.
Public Property Get Token() As ROneCOne
    RequireRole ROLE_ASYNC_OP, "Token"
    If mOpCts Is Nothing Then
        RaiseError ERROR_INVALID_OPERATION, "Token", _
            "Call WithCancellation before reading Token."
    End If
    Set Token = mOpCts.Token
End Property

Public Function Disables(ParamArray componentIds() As Variant) As ReDimUI
    Dim idx As Long

    RequireRole ROLE_ASYNC_OP, "Disables"
    RequireNotRunning "Disables"
    For idx = LBound(componentIds) To UBound(componentIds)
        mOpDisableIds.Add CStr(componentIds(idx))
    Next idx
    Set Disables = Me
End Function

Public Function ShowsSpinner(ByVal spinnerId As String) As ReDimUI
    RequireRole ROLE_ASYNC_OP, "ShowsSpinner"
    RequireNotRunning "ShowsSpinner"
    mOpSpinnerId = spinnerId
    Set ShowsSpinner = Me
End Function

Public Function OnDone(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_ASYNC_OP, "OnDone"
    mOpDoneProc = handlerProc
    Set OnDone = Me
End Function

Public Function OnFail(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_ASYNC_OP, "OnFail"
    mOpFailProc = handlerProc
    Set OnFail = Me
End Function

Public Function OnCancel(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_ASYNC_OP, "OnCancel"
    mOpCancelProc = handlerProc
    Set OnCancel = Me
End Function

Public Function TracksState(ByVal stateKey As String) As ReDimUI
    RequireRole ROLE_ASYNC_OP, "TracksState"
    mOpStatusKey = stateKey
    Set TracksState = Me
End Function

Public Sub Start()
    Dim hostApp As ReDimUI

    RequireRole ROLE_ASYNC_OP, "Start"
    RequireNotRunning "Start"
    Set hostApp = ReDimUI.App(mOwnerAppId)
    If LenB(mOpRunsProc) > 0 Then
        If mOpCts Is Nothing Then
            Set mOpTask = ROneCOne.Task.Run(ROneCOne.Action(mOpRunsProc))
        Else
            Set mOpTask = ROneCOne.Task.Run( _
                ROneCOne.Action(mOpRunsProc), mOpCts.Token)
        End If
    End If
    If mOpTask Is Nothing Then
        RaiseError ERROR_INVALID_OPERATION, "Start", _
            "Async op '" & mComponentId & "' needs RunsProc or RunsTask first."
    End If
    mOpLastError = vbNullString
    mOpRunning = True
    SetOpControlsBusy hostApp, True
    If LenB(mOpStatusKey) > 0 Then hostApp.SetState mOpStatusKey, "running"
    ReDimUI.RequestPump
End Sub

Friend Property Get OpIsRunning() As Boolean
    OpIsRunning = mOpRunning
End Property

' Whether the op or job is running now: started and not yet finished,
' failed, or cancelled.
Public Property Get IsRunning() As Boolean
    Select Case mRole
        Case ROLE_ASYNC_OP
            IsRunning = mOpRunning
        Case ROLE_JOB
            IsRunning = mJobRunning
        Case Else
            RaiseError ERROR_INVALID_OPERATION, "IsRunning", _
                "IsRunning applies to an async op or a job; this value is " & _
                RoleWords(mRole) & "."
    End Select
End Property

Friend Property Get OpLastError() As String
    OpLastError = mOpLastError
End Property

Friend Sub RequestOpCancel()
    RequireRole ROLE_ASYNC_OP, "RequestOpCancel"
    ' An op at rest has nothing to cancel, with or without a token source:
    ' cancelling its token would cancel the next run the moment it
    ' started, and one built without WithCancellation raised, as every
    ' OnClickAsync op is, from a Cancel button pressed with nothing running.
    If Not mOpRunning Then Exit Sub
    If mOpCts Is Nothing Then
        RaiseError ERROR_INVALID_OPERATION, "CancelAsync", _
            "Async op '" & mComponentId & "' was not built with WithCancellation."
    End If
    mOpCts.Cancel
End Sub

Friend Sub TickOp(ByVal hostApp As ReDimUI)
    Dim senderValue As ReDimUI
    Dim priorApp As ReDimUI
    Dim priorSender As ReDimUI
    Dim discardedApp As ReDimUI
    Dim discardedSender As ReDimUI
    Dim advanceError As Long
    Dim advanceSource As String
    Dim advanceDescription As String

    If Not mOpRunning Then Exit Sub
    ' The body runs here, in the pump, long after the click: an
    ' OnClickAsync body sees the control clicked as ReDimUI.Sender, so
    ' buttons told apart by their Tag can share it, and any other op's body
    ' sees the op, as its outcome handlers do.
    Set senderValue = Me
    If LenB(mOpSenderId) > 0 Then
        If Not hostApp.TryGetComponent(mOpSenderId, senderValue) Then Set senderValue = Me
    End If
    ReDimUI.SwapSender hostApp, senderValue, priorApp, priorSender
    On Error Resume Next
    mOpTask.AdvanceTask
    advanceError = Err.Number
    advanceSource = Err.Source
    advanceDescription = Err.Description
    On Error GoTo 0
    ReDimUI.SwapSender priorApp, priorSender, discardedApp, discardedSender
    If advanceError <> 0 Then Err.Raise advanceError, advanceSource, advanceDescription
    If Not mOpTask.IsCompleted Then Exit Sub
    FinishOp hostApp
End Sub

Private Sub FinishOp(ByVal hostApp As ReDimUI)
    Dim outcomeProc As String
    Dim outcomeState As String
    Dim listenerFailure As String

    mOpRunning = False
    If mOpTask.IsFaulted Then
        outcomeState = "failed"
        outcomeProc = mOpFailProc
        On Error Resume Next
        mOpLastError = mOpTask.Exception.Message
        On Error GoTo 0
    ElseIf mOpTask.IsCanceled Then
        outcomeState = "canceled"
        outcomeProc = mOpCancelProc
    Else
        outcomeState = "done"
        outcomeProc = mOpDoneProc
    End If
    ' A cancelled token stays cancelled: the next run, and the Token read
    ' for it, get a fresh one.
    If Not mOpCts Is Nothing Then
        If mOpCts.IsCancellationRequested Then Set mOpCts = ROneCOne.CancellationTokenSource
    End If
    SetOpControlsBusy hostApp, False
    ' A listener on the tracked key, or a draw of a control bound to it,
    ' that raises must not cost the op its outcome handler; the error goes
    ' to the app's error sink.
    If LenB(mOpStatusKey) > 0 Then
        On Error Resume Next
        hostApp.SetState mOpStatusKey, outcomeState
        If Err.Number <> 0 Then
            listenerFailure = "ReDim async op '" & mComponentId & _
                "' could not record its state: " & Err.Description
        End If
        On Error GoTo 0
        If LenB(listenerFailure) > 0 Then hostApp.ReportAppError listenerFailure
    End If
    If mOpTask.IsFaulted Then
        hostApp.ReportAppError "ReDim async op '" & mComponentId & _
            "' failed: " & mOpLastError
    End If
    ' The handler runs with the op as ReDimUI.Sender, so it can read
    ' Sender.Task, and its errors reach the app's error sink.
    If LenB(outcomeProc) > 0 Then ReDimUI.RunHandlerAs hostApp, Me, outcomeProc
End Sub

' The ROneCOne task an op runs or ran, for its outcome handlers:
' ReDimUI.Sender.Task.Result inside OnDone. Nothing before the op starts.
Public Property Get Task() As ROneCOne
    RequireRole ROLE_ASYNC_OP, "Task"
    Set Task = mOpTask
End Property

Private Sub SetOpControlsBusy(ByVal hostApp As ReDimUI, ByVal busyValue As Boolean)
    Dim disabledId As Variant
    Dim componentValue As ReDimUI
    Dim spinnerValue As ReDimUI

    ' An op finishing lets a control go only when no other op still
    ' running holds it: ops sharing a spinner hid it, and freed a button
    ' they disabled, while one of them was still at work.
    For Each disabledId In mOpDisableIds
        If busyValue Or Not hostApp.OtherOpHolds(CStr(disabledId), Me) Then
            If hostApp.TryGetComponent(CStr(disabledId), componentValue) Then
                componentValue.SetBusy busyValue
            End If
        End If
    Next disabledId
    If LenB(mOpSpinnerId) > 0 Then
        If busyValue Or Not hostApp.OtherOpHolds(mOpSpinnerId, Me) Then
            If hostApp.TryGetComponent(mOpSpinnerId, spinnerValue) Then
                spinnerValue.Visible busyValue
            End If
        End If
    End If
End Sub

' Whether the op, while it runs, holds a control: disables it or shows it
' as its spinner.
Friend Function OpHoldsControl(ByVal heldId As String) As Boolean
    Dim disabledId As Variant

    If Not mOpRunning Then Exit Function
    If StrComp(mOpSpinnerId, heldId, vbTextCompare) = 0 Then
        OpHoldsControl = True
        Exit Function
    End If
    If mOpDisableIds Is Nothing Then Exit Function
    For Each disabledId In mOpDisableIds
        If StrComp(CStr(disabledId), heldId, vbTextCompare) = 0 Then
            OpHoldsControl = True
            Exit Function
        End If
    Next disabledId
End Function

' Whether an op of the app other than exceptOp still running holds the
' control.
Friend Function OtherOpHolds(ByVal heldId As String, ByVal exceptOp As ReDimUI) As Boolean
    Dim opValue As ReDimUI

    RequireRole ROLE_APP, "OtherOpHolds"
    For Each opValue In mAsyncOps
        If Not opValue Is exceptOp Then
            If opValue.OpHoldsControl(heldId) Then
                OtherOpHolds = True
                Exit Function
            End If
        End If
    Next opValue
End Function

Private Sub RequireNotRunning(ByVal memberName As String)
    If mOpRunning Then
        RaiseError ERROR_INVALID_OPERATION, memberName, _
            "Async op '" & mComponentId & "' is already running."
    End If
    If mJobRunning Then
        RaiseError ERROR_INVALID_OPERATION, memberName, _
            "Job '" & mComponentId & "' is already running."
    End If
End Sub

' =====================================================================
' Jobs: chunked CPU-bound work driven inside a per-tick budget
' =====================================================================

Friend Sub ConfigureJob(ByVal ownerAppId As String, ByVal jobId As String)
    mRole = ROLE_JOB
    mOwnerAppId = ownerAppId
    mComponentId = jobId
    mJobBudgetMs = 15
End Sub

' The step procedure is a zero-argument Function returning True when the job
' has finished. It runs repeatedly inside each tick until the budget expires.
Public Function Steps(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_JOB, "Steps"
    RequireNotRunning "Steps"
    mJobStepProc = handlerProc
    Set Steps = Me
End Function

Public Function BudgetMs(ByVal budget As Long) As ReDimUI
    RequireRole ROLE_JOB, "BudgetMs"
    If budget < 1 Then budget = 1
    mJobBudgetMs = budget
    mJobBudgetExplicit = True
    mJobPaceMs = 0
    Set BudgetMs = Me
End Function

' Paced mode: at most one step per interval, for game loops and animations
' where cadence matters more than throughput. Callable while running so a
' game can change speed live.
Public Function PacedMs(ByVal paceMs As Long) As ReDimUI
    RequireRole ROLE_JOB, "PacedMs"
    If paceMs < 1 Then paceMs = 1
    mJobPaceMs = paceMs
    Set PacedMs = Me
End Function

Public Function JobOnDone(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_JOB, "JobOnDone"
    mJobDoneProc = handlerProc
    Set JobOnDone = Me
End Function

Public Function JobOnFail(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_JOB, "JobOnFail"
    mJobFailProc = handlerProc
    Set JobOnFail = Me
End Function

Public Function JobOnCancel(ByVal handlerProc As String) As ReDimUI
    RequireRole ROLE_JOB, "JobOnCancel"
    mJobCancelProc = handlerProc
    Set JobOnCancel = Me
End Function

Public Sub StartJob()
    RequireRole ROLE_JOB, "StartJob"
    RequireNotRunning "StartJob"
    If LenB(mJobStepProc) = 0 Then
        RaiseError ERROR_INVALID_OPERATION, "StartJob", _
            "Job '" & mComponentId & "' needs Steps first."
    End If
    mJobCancelRequested = False
    mJobRunning = True
    ReDimUI.RequestPump
End Sub

Friend Property Get JobIsRunning() As Boolean
    JobIsRunning = mJobRunning
End Property

' The budget the job's last work pass ran on, in milliseconds, for tests:
' how many steps fit in it depends on the clock's granularity as well.
Friend Property Get LastBudgetMs() As Long
    LastBudgetMs = mJobLastBudgetMs
End Property

Friend Sub RequestJobCancel()
    RequireRole ROLE_JOB, "RequestJobCancel"
    mJobCancelRequested = True
End Sub

Friend Sub TickJob( _
    ByVal hostApp As ReDimUI, _
    ByVal nowMs As LongLong, _
    ByVal runWork As Boolean, _
    ByVal animating As Boolean _
)
    Dim stepDone As Variant
    Dim effectiveBudget As Long

    If Not mJobRunning Then Exit Sub
    If mJobCancelRequested Then
        FinishJob hostApp, mJobCancelProc
        Exit Sub
    End If
    On Error GoTo StepFailed
    If mJobPaceMs > 0 Then
        If nowMs - mJobLastStepMs < CLngLng(mJobPaceMs) Then Exit Sub
        mJobLastStepMs = nowMs
        stepDone = ReDimUI.RunStepAs(hostApp, Me, mJobStepProc)
        ' A step that unmounted the job's app has stopped the job.
        If mJobRunning And CBool(stepDone) Then FinishJob hostApp, mJobDoneProc
        On Error GoTo 0
        Exit Sub
    End If
    If Not runWork Then
        On Error GoTo 0
        Exit Sub
    End If
    ' While something animates, a default budget yields to the frame rate;
    ' an explicit BudgetMs is always honored as given. Budget timing uses
    ' the precise clock so sub-16 ms budgets mean what they say.
    effectiveBudget = mJobBudgetMs
    If animating And Not mJobBudgetExplicit Then effectiveBudget = 8
    mJobLastBudgetMs = effectiveBudget
    Dim startedPreciseMs As Double
    startedPreciseMs = PreciseNowMs()
    Do
        stepDone = ReDimUI.RunStepAs(hostApp, Me, mJobStepProc)
        ' A step that unmounted the job's app has stopped the job.
        If Not mJobRunning Then Exit Sub
        If CBool(stepDone) Then
            FinishJob hostApp, mJobDoneProc
            Exit Sub
        End If
        If mJobCancelRequested Then
            FinishJob hostApp, mJobCancelProc
            Exit Sub
        End If
    Loop While PreciseNowMs() - startedPreciseMs < effectiveBudget
    On Error GoTo 0
    Exit Sub

StepFailed:
    Dim failure As String
    failure = "ReDim job '" & mComponentId & "' failed: " & Err.Description
    On Error GoTo 0
    FinishJob hostApp, mJobFailProc
    hostApp.ReportAppError failure
End Sub

' An op or job whose app unmounts stops where it is, running no outcome
' handler, since the app it would report to is gone.
Friend Sub AbandonWork()
    If mOpRunning Then
        mOpRunning = False
        If Not mOpCts Is Nothing Then
            mOpCts.Cancel
            Set mOpCts = ROneCOne.CancellationTokenSource
        End If
    End If
    mJobRunning = False
    mJobCancelRequested = False
End Sub

Private Sub FinishJob(ByVal hostApp As ReDimUI, ByVal outcomeProc As String)
    mJobRunning = False
    mJobCancelRequested = False
    ' The handler runs with the job as ReDimUI.Sender, and its errors
    ' reach the app's error sink.
    If LenB(outcomeProc) > 0 Then ReDimUI.RunHandlerAs hostApp, Me, outcomeProc
End Sub

' =====================================================================
' Theme configuration
' =====================================================================

Friend Sub ConfigureTheme( _
    ByVal primaryRgb As Long, ByVal onPrimaryRgb As Long, _
    ByVal surfaceRgb As Long, ByVal onSurfaceRgb As Long, _
    ByVal mutedRgb As Long, ByVal onMutedRgb As Long, _
    ByVal successRgb As Long, ByVal dangerRgb As Long, _
    ByVal borderRgb As Long, ByVal canvasRgb As Long, _
    ByVal fontFace As String, ByVal fontPoints As Double _
)
    mRole = ROLE_THEME
    mThemePrimary = primaryRgb
    mThemeOnPrimary = onPrimaryRgb
    mThemeSurface = surfaceRgb
    mThemeOnSurface = onSurfaceRgb
    mThemeMuted = mutedRgb
    mThemeOnMuted = onMutedRgb
    mThemeSuccess = successRgb
    mThemeDanger = dangerRgb
    mThemeBorder = borderRgb
    mThemeCanvas = canvasRgb
    mThemeFontName = fontFace
    mThemeFontSize = fontPoints
    mThemeHoverTint = 8
    mThemePressTint = 16
    ReviseTheme
End Sub

' The number of a look, given as its tokens joined: the one issued the
' first time the factory saw the look, so a fresh ThemeLight drawn over
' another leaves every control as it is.
Friend Function LookRevision(ByVal lookKey As String) As Long
    If Not IsFactory(Me) Then
        LookRevision = ReDimUI.LookRevision(lookKey)
        Exit Function
    End If
    If mLookRevisions Is Nothing Then Set mLookRevisions = New Collection
    On Error Resume Next
    LookRevision = mLookRevisions.Item(lookKey)
    On Error GoTo 0
    If LookRevision > 0 Then Exit Function
    mThemeRevisionsIssued = mThemeRevisionsIssued + 1
    LookRevision = mThemeRevisionsIssued
    mLookRevisions.Add LookRevision, lookKey
End Function

Friend Property Get ThemeRevision() As Long
    ThemeRevision = mThemeRevision
End Property

' A With builder's check, before it changes anything: the theme role.
Private Sub EditTheme(ByVal memberName As String)
    RequireRole ROLE_THEME, memberName
End Sub

' The theme's revision after its tokens changed: its look's number, so
' controls drawn in another look repaint and those in this one stay.
Private Sub ReviseTheme()
    mThemeRevision = ReDimUI.LookRevision(mThemePrimary & "|" & mThemeOnPrimary & "|" & _
        mThemeSurface & "|" & mThemeOnSurface & "|" & mThemeMuted & "|" & mThemeOnMuted & _
        "|" & mThemeSuccess & "|" & mThemeDanger & "|" & mThemeBorder & "|" & mThemeCanvas & _
        "|" & mThemeFontName & "|" & CStr(mThemeFontSize) & "|" & CStr(mThemeHoverTint) & _
        "|" & CStr(mThemePressTint))
End Sub

Public Property Get PrimaryColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "PrimaryColor"
    PrimaryColor = mThemePrimary
End Property

Public Property Get OnPrimaryColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "OnPrimaryColor"
    OnPrimaryColor = mThemeOnPrimary
End Property

Public Property Get SurfaceColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "SurfaceColor"
    SurfaceColor = mThemeSurface
End Property

Public Property Get OnSurfaceColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "OnSurfaceColor"
    OnSurfaceColor = mThemeOnSurface
End Property

Public Property Get MutedColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "MutedColor"
    MutedColor = mThemeMuted
End Property

Public Property Get OnMutedColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "OnMutedColor"
    OnMutedColor = mThemeOnMuted
End Property

Public Property Get SuccessColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "SuccessColor"
    SuccessColor = mThemeSuccess
End Property

Public Property Get DangerColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "DangerColor"
    DangerColor = mThemeDanger
End Property

' Amber for warnings: dark on light surfaces and bright on dark ones, so
' it keeps its contrast in every theme without a slot of its own.
Public Property Get WarningColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "WarningColor"
    If RelativeLuminance(mThemeSurface) < 0.2 Then
        WarningColor = RGB(252, 200, 60)
    Else
        WarningColor = RGB(157, 93, 0)
    End If
End Property

Public Property Get BorderColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "BorderColor"
    BorderColor = mThemeBorder
End Property

Public Property Get CanvasColor() As Long
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "CanvasColor"
    CanvasColor = mThemeCanvas
End Property

Public Property Get FontName() As String
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "FontName"
    FontName = mThemeFontName
End Property

Public Property Get BaseFontSize() As Double
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "BaseFontSize"
    BaseFontSize = mThemeFontSize
End Property

Public Property Get HoverTintPercent() As Double
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "HoverTintPercent"
    HoverTintPercent = mThemeHoverTint
End Property

Public Property Get PressTintPercent() As Double
    If mRole <> ROLE_THEME Then RequireRole ROLE_THEME, "PressTintPercent"
    PressTintPercent = mThemePressTint
End Property

Public Function WithPrimary( _
    ByVal primaryRgb As Long, _
    ByVal onPrimaryRgb As Long _
) As ReDimUI
    EditTheme "WithPrimary"
    mThemePrimary = primaryRgb
    mThemeOnPrimary = onPrimaryRgb
    ReviseTheme
    Set WithPrimary = Me
End Function

Public Function WithFont( _
    ByVal fontFace As String, _
    ByVal fontPoints As Double _
) As ReDimUI
    EditTheme "WithFont"
    mThemeFontName = fontFace
    mThemeFontSize = fontPoints
    ReviseTheme
    Set WithFont = Me
End Function

' The rest of a theme's colors, each builder a fill and the ink drawn on
' it where the pair goes together, so a custom theme needs no Friend
' calls. ContrastReport checks the result.
Public Function WithSurface(ByVal surfaceRgb As Long, ByVal onSurfaceRgb As Long) As ReDimUI
    EditTheme "WithSurface"
    mThemeSurface = surfaceRgb
    mThemeOnSurface = onSurfaceRgb
    ReviseTheme
    Set WithSurface = Me
End Function

Public Function WithMuted(ByVal mutedRgb As Long, ByVal onMutedRgb As Long) As ReDimUI
    EditTheme "WithMuted"
    mThemeMuted = mutedRgb
    mThemeOnMuted = onMutedRgb
    ReviseTheme
    Set WithMuted = Me
End Function

Public Function WithStatus(ByVal successRgb As Long, ByVal dangerRgb As Long) As ReDimUI
    EditTheme "WithStatus"
    mThemeSuccess = successRgb
    mThemeDanger = dangerRgb
    ReviseTheme
    Set WithStatus = Me
End Function

Public Function WithBorder(ByVal borderRgb As Long) As ReDimUI
    EditTheme "WithBorder"
    mThemeBorder = borderRgb
    ReviseTheme
    Set WithBorder = Me
End Function

Public Function WithCanvas(ByVal canvasRgb As Long) As ReDimUI
    EditTheme "WithCanvas"
    mThemeCanvas = canvasRgb
    ReviseTheme
    Set WithCanvas = Me
End Function

' How far PointerEffects moves the fill under the pointer toward its ink,
' in percent: hoverPercent while the pointer rests on it and pressPercent
' while it is pressed, 8 and 16 unless set. 0 leaves the fill as it is.
' A stronger tint lowers the contrast of the words on a tinted fill.
Public Function WithPointerTint( _
    ByVal hoverPercent As Double, _
    ByVal pressPercent As Double _
) As ReDimUI
    EditTheme "WithPointerTint"
    If hoverPercent < 0 Or hoverPercent > 100 Or pressPercent < 0 Or pressPercent > 100 Then
        RaiseError ERROR_INVALID_ARGUMENT, "WithPointerTint", _
            "the tints are percents from 0 to 100."
    End If
    mThemeHoverTint = hoverPercent
    mThemePressTint = pressPercent
    ReviseTheme
    Set WithPointerTint = Me
End Function

' =====================================================================
' Shared helpers
' =====================================================================

Friend Property Get FactoryPointer() As LongPtr
    FactoryPointer = ObjPtr(Me)
End Property

Private Function IsFactory(ByVal instance As ReDimUI) As Boolean
    IsFactory = (ObjPtr(instance) = ReDimUI.FactoryPointer)
End Function

Private Sub EnsureFactory()
    If mApps Is Nothing Then Set mApps = New Collection
End Sub

Private Function ParseShapeName( _
    ByVal fullShapeName As String, _
    ByRef targetAppId As String, _
    ByRef targetComponentId As String, _
    ByRef targetPart As String _
) As Boolean
    Dim remainder As String
    Dim separatorAt As Long
    Dim partAt As Long

    targetPart = vbNullString
    If Left$(fullShapeName, Len(SHAPE_PREFIX)) <> SHAPE_PREFIX Then Exit Function
    remainder = Mid$(fullShapeName, Len(SHAPE_PREFIX) + 1)
    separatorAt = InStr(1, remainder, "_")
    If separatorAt = 0 Then Exit Function
    targetAppId = Left$(remainder, separatorAt - 1)
    targetComponentId = Mid$(remainder, separatorAt + 1)
    partAt = InStr(1, targetComponentId, PART_SEPARATOR)
    If partAt > 0 Then
        targetPart = Mid$(targetComponentId, partAt + Len(PART_SEPARATOR))
        targetComponentId = Left$(targetComponentId, partAt - 1)
    End If
    ParseShapeName = (LenB(targetAppId) > 0 And LenB(targetComponentId) > 0)
End Function

Private Sub RequireIdentifier( _
    ByVal candidate As String, _
    ByVal allowUnderscore As Boolean, _
    ByVal memberName As String, _
    ByVal argumentName As String _
)
    Dim idx As Long
    Dim code As Integer

    If LenB(candidate) = 0 Then
        RaiseError ERROR_INVALID_ARGUMENT, memberName, argumentName & " is required."
    End If
    For idx = 1 To Len(candidate)
        code = Asc(UCase$(Mid$(candidate, idx, 1)))
        If Not ((code >= 65 And code <= 90) Or (code >= 48 And code <= 57) _
            Or (allowUnderscore And code = 95)) Then
            RaiseError ERROR_INVALID_ARGUMENT, memberName, _
                argumentName & " may contain only letters, digits" & _
                IIf(allowUnderscore, ", and single underscores.", ".")
        End If
    Next idx
    If allowUnderscore Then
        If InStr(1, candidate, PART_SEPARATOR) > 0 Then
            RaiseError ERROR_INVALID_ARGUMENT, memberName, _
                argumentName & " may not contain a double underscore."
        End If
        ' Shape names join ids with underscores, so an id's own underscore
        ' at either end would read as the part separator.
        If Left$(candidate, 1) = "_" Or Right$(candidate, 1) = "_" Then
            RaiseError ERROR_INVALID_ARGUMENT, memberName, _
                argumentName & " may not start or end with an underscore."
        End If
    End If
End Sub

Private Sub RequireRole(ByVal expectedRole As Long, ByVal memberName As String)
    If mRole <> expectedRole Then
        RaiseError ERROR_INVALID_OPERATION, memberName, _
            memberName & " applies to " & RoleWords(expectedRole) & _
            "; this value is " & RoleWords(mRole) & "."
    End If
End Sub

' A kind as its factory names it, for error messages.
Private Function KindName(ByVal kindCode As Long) As String
    Select Case kindCode
        Case KIND_BUTTON: KindName = "Button"
        Case KIND_LABEL: KindName = "Label"
        Case KIND_CARD: KindName = "Card"
        Case KIND_PROGRESS: KindName = "ProgressBar"
        Case KIND_SPINNER: KindName = "Spinner"
        Case KIND_TOGGLE: KindName = "Toggle"
        Case KIND_INPUT: KindName = "TextInput"
        Case KIND_TOAST: KindName = "Toast"
        Case KIND_SELECT: KindName = "SelectBox or MenuButton"
        Case KIND_TICKBOX: KindName = "TickBox"
        Case KIND_RADIO: KindName = "RadioGroup"
        Case KIND_STEPPER: KindName = "Stepper"
        Case KIND_SLIDEBAR: KindName = "SlideBar"
        Case KIND_COMBO: KindName = "ComboBox"
        Case KIND_TRANSFER: KindName = "TransferList"
        Case KIND_CHECKLIST: KindName = "CheckList"
        Case KIND_IMAGE: KindName = "Image"
        Case KIND_SKELETON: KindName = "Skeleton"
        Case KIND_TABS: KindName = "Tabs"
        Case KIND_DATE: KindName = "DatePicker"
        Case KIND_TABLE: KindName = "Table"
        Case KIND_BADGE: KindName = "Badge"
        Case KIND_STACK: KindName = "Stack"
        Case KIND_EXPANDER: KindName = "Expander"
        Case KIND_SPARKLINE: KindName = "Sparkline"
        Case Else: KindName = "a built-in control"
    End Select
End Function

' A role as the error messages name it.
Private Function RoleWords(ByVal roleValue As Long) As String
    Select Case roleValue
        Case ROLE_APP
            RoleWords = "an app"
        Case ROLE_COMPONENT
            RoleWords = "a component"
        Case ROLE_THEME
            RoleWords = "a theme"
        Case ROLE_ASYNC_OP
            RoleWords = "an async op"
        Case ROLE_JOB
            RoleWords = "a job"
        Case Else
            RoleWords = "the ReDimUI factory"
    End Select
End Function

' A component's errors lead with its id, so a failure in a long build
' names the control that raised it.
Private Sub RaiseError( _
    ByVal errNumber As Long, _
    ByVal memberName As String, _
    ByVal messageText As String _
)
    If mRole = ROLE_COMPONENT And LenB(mComponentId) > 0 Then
        messageText = "Component '" & mComponentId & "': " & messageText
    End If
    Err.Raise errNumber, "ReDimUI." & memberName, messageText
End Sub

Private Function BoolToMso(ByVal flag As Boolean) As Long
    If flag Then BoolToMso = msoTrue Else BoolToMso = msoFalse
End Function

' Millisecond clock from QueryPerformanceCounter: sub-millisecond precision
' regardless of the system timer resolution. Deltas only; its epoch is not
' comparable to GetTickCount64.
Private Function PreciseNowMs() As Double
    Static ticksPerSecond As LongLong
    Dim counter As LongLong

    If ticksPerSecond = 0 Then QueryPerformanceFrequency ticksPerSecond
    QueryPerformanceCounter counter
    PreciseNowMs = counter * 1000# / ticksPerSecond
End Function

Private Sub AssignVariant(ByRef receiver As Variant, ByVal payload As Variant)
    If IsObject(payload) Then
        Set receiver = payload
    Else
        receiver = payload
    End If
End Sub

Private Function TryGetItem( _
    ByVal store As Collection, _
    ByVal lookupKey As String, _
    ByRef found As Variant _
) As Boolean
    On Error GoTo Missing
    AssignVariant found, store.Item(lookupKey)
    TryGetItem = True
Missing:
End Function

Private Function TryGetObject( _
    ByVal store As Collection, _
    ByVal lookupKey As String, _
    ByRef found As ReDimUI _
) As Boolean
    On Error GoTo Missing
    Set found = store.Item(lookupKey)
    TryGetObject = True
Missing:
End Function

Private Sub ReplaceItem( _
    ByVal store As Collection, _
    ByVal lookupKey As String, _
    ByVal payload As Variant _
)
    On Error Resume Next
    store.Remove lookupKey
    On Error GoTo 0
    store.Add payload, lookupKey
End Sub
