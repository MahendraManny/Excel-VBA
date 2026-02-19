Attribute VB_Name = "Worksheets_Events_Second"

'------------------------------------------------------
' WHAT "BEFORE" MEANS IN BEFOREDOUBLECLICK & BEFORERIGHTCLICK
'------------------------------------------------------
'
' The word "Before" means:
' --> Your VBA code runs BEFORE Excel performs its default action.
'
' Excel has built-in default actions:
'   - Double-click: enters edit mode / drill down / open comment / follow hyperlink
'   - Right-click: opens context menu (Cut, Copy, Paste, etc.)
'
' When these events fire, Excel is ABOUT to perform its default action,
' but FIRST gives you a chance to:
'   ? Replace the action
'   ? Block the action
'   ? Add custom functionality
'
' VBA gives a special argument: Cancel
' Setting: Cancel = True
' means: "Excel, do NOT perform the default action. I will handle it."
'
'------------------------------------------------------
' 1. Worksheet_BeforeDoubleClick
'------------------------------------------------------
'
' Default Excel action (without VBA):
'   Double-click ? Excel enters edit mode.
'
' With this event:
'   The event triggers BEFORE Excel enters edit mode.
'
' Example:
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Cancel = True   'Stops Excel's default edit mode
    MsgBox "I am handling the double-click myself!"
End Sub
'
' What happens:
'   - Excel intends to enter edit mode
'   - BEFORE it does ? this event runs
'   - Cancel = True blocks the default action
'   - Custom behavior runs instead
'
'------------------------------------------------------
' 2. Worksheet_BeforeRightClick
'------------------------------------------------------
'
' Default Excel action (without VBA):
'   Right-click ? context menu appears.
'
' With this event:
'   The event runs BEFORE Excel displays the right-click menu.
'
' Example:
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    Cancel = True   'Stops the context menu
    MsgBox "Custom right-click menu triggered!"
End Sub
'
' What happens:
'   - Excel is about to show the context menu
'   - BEFORE that happens ? this event fires
'   - Cancel = True blocks the menu
'   - Custom code replaces the action
'
'------------------------------------------------------
' REAL-LIFE ANALOGY
'------------------------------------------------------
'
' Think of "Before" events like a security guard at a door:
'
' Excel: "I am about to enter the room (default action)."
'
' Event: "WAIT! Let me check first."
'
' If you set Cancel = True:
' Excel: "Okay, I won't enter. You take over."
'
'------------------------------------------------------
' SUMMARY
'------------------------------------------------------
'
' Event Name              Meaning of "Before"                What You Control
' ------------------      -------------------------------    -------------------------
' BeforeDoubleClick       Runs before Excel enters edit mode  Replace or block action
' BeforeRightClick        Runs before context menu appears    Custom menus / block menu
'
'------------------------------------------------------
' END OF MODULE
'=============================================
