on run argv
    set fixtureFile to (POSIX file (item 1 of argv)) as alias
    set outputFile to POSIX file (item 2 of argv)
    tell application "Microsoft PowerPoint"
        open fixtureFile
        set fixtureDeck to presentation (item 3 of argv)
        try
            set slideCount to count of slides of fixtureDeck
            save fixtureDeck in outputFile as save as PDF
            set evidence to "OK|" & slideCount & "|" & (version as text)
        on error errorText number errorNumber
            close fixtureDeck saving no
            error errorText number errorNumber
        end try
        close fixtureDeck saving no
        return evidence
    end tell
end run
