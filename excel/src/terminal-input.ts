// A reference may only enter the terminal through an explicit user action.
// Enter, pasted commands and terminal protocol packets pass through unchanged.
export class TerminalInput {
  attach(ref: string, bracketed: boolean) {
    const text = ref + ' '
    return bracketed ? '\x1b[200~' + text + '\x1b[201~' : text
  }
}
