-- Invoked once per step, after the native helper has checked PID, launch time,
-- the exact test filename and the expected sheet.
on run inputs
    set pid to item 1 of inputs as integer
    set fileName to item 2 of inputs
    set actionName to item 3 of inputs
    set outputName to item 4 of inputs
    set destination to item 5 of inputs
    tell application "System Events"
        tell (first process whose unix id is pid)
            set ready to false
            repeat with i from 1 to 20
                try
                    if frontmost and name is "wpsoffice" then
                        if actionName is "open" then
                            set ready to name of front window contains fileName
                        else if (count of windows) ≥ 2 then
                            set ready to ((name of front window is in {"另存为", "Save As"}) and (name of second window contains fileName))
                        end if
                    end if
                end try
                if ready then exit repeat
                delay 0.15
            end repeat
            if not ready or frontmost is false then error "Incorrect WPS process or window"
            if actionName is "open" then
                keystroke "s" using {command down, shift down}
            else if actionName is "name" then
                keystroke outputName
                delay 0.5
                if frontmost is false or name of second window does not contain fileName then error "Lost Save As sheet"
                keystroke "g" using {command down, shift down}
                delay 0.65
            else if actionName is "directory" then
                set field to value of attribute "AXFocusedUIElement"
                if (value of attribute "AXRole" of field) is not "AXTextField" then error "Incorrect folder picker"
                set value of field to destination
                if value of field is not destination then error "Output directory mismatch"
                delay 1
                if frontmost is false or name of second window does not contain fileName then error "Lost folder picker"
                key code 36
            else if actionName is "submit" then
                key code 36
            else
                error "Invalid test step"
            end if
        end tell
    end tell
end run
