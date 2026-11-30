on run argv
    set requestedPath to item 1 of argv
    set shouldReload to false
    if (count of argv) > 1 then set shouldReload to (item 2 of argv is "reload")
    tell application "Microsoft PowerPoint"
        with timeout of 35 seconds
            set beforeList to name of every add in
            set existingName to ""
            if beforeList contains "SlideFlowTimeline" then
                set existingName to "SlideFlowTimeline"
            else if beforeList contains "SlideFlowTimeline.ppam" then
                set existingName to "SlideFlowTimeline.ppam"
            end if
            if existingName is not "" then
                set actualPath to full name of add in existingName
                if actualPath is requestedPath then
                    if shouldReload and (loaded of add in existingName) then set loaded of add in existingName to false
                    if not (loaded of add in existingName) then set loaded of add in existingName to true
                    try
                        set auto load of add in existingName to true
                    end try
                    if loaded of add in existingName then return "ready"
                else
                    -- Migrate only our unique support component from its former location.
                    if loaded of add in existingName then set loaded of add in existingName to false
                    try
                        set auto load of add in existingName to false
                        set registered of add in existingName to false
                    end try
                end if
            end if
            set a to register add in (item 1 of argv)
            set loaded of a to true
            if not (loaded of a) then error "PowerPoint has not enabled the SlideFlow Timeline add-in."
            try
                set auto load of a to true
            end try
        end timeout
    end tell
    return "ready"
end run
