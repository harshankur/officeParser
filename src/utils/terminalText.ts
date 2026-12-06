/**
 * Text as it may be printed to a terminal: every control character a terminal acts on written as
 * U+FFFD. A document's text printed as it is can change the window title, clear the screen or write to
 * the clipboard (OSC 52) of whoever runs the CLI on it. Kept: tab, line feed, and a carriage return
 * before a line feed (a Windows line end). Replaced: every other C0 control, DEL, and the C1 controls
 * U+0080 to U+009F, which some terminals read as escape sequences too.
 */
export function withoutTerminalControls(text: string): string {
    return text.replace(/\r(?!\n)|[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, '\uFFFD');
}
