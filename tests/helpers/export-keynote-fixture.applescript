-- Keynote imports a PPTX as a new document, sometimes without a backing file.
-- The caller stages the fixture under a fresh UUID filename for this run.
on run argv
    set fixtureFile to (POSIX file (item 1 of argv)) as alias
    set fixtureStem to item 2 of argv
    set pdfFile to POSIX file (item 3 of argv)
    tell application "Keynote"
        activate
        set existingIDs to {}
        repeat with n from 1 to (count of documents)
            set end of existingIDs to id of document n
        end repeat
        ignoring application responses
            open fixtureFile
        end ignoring
        set deadline to (current date) + 30
        repeat while (current date) < deadline
            repeat with n from 1 to (count of documents)
                set fixtureID to id of document n
                if fixtureID is not in existingIDs then
                    set fixtureName to name of document id fixtureID
                    if fixtureName is fixtureStem or fixtureName is (fixtureStem & ".pptx") then
                        set slideCount to count of slides of document id fixtureID
                        if slideCount > 0 then
                            export document id fixtureID to pdfFile as PDF
                            close document id fixtureID saving no
                            return "OK|" & slideCount
                        end if
                    end if
                end if
            end repeat
            delay 0.25
        end repeat
    end tell
    error "Keynote did not open the uniquely named viewer fixture."
end run
