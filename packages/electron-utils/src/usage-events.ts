/** Anonymous usage events are sent by the shell; an app's main process names
 * one here. Without a reporter (an app running on its own) nothing is sent. */
let usageReporter: ((name: string) => void) | null = null

export function setUsageReporter(report: ((name: string) => void) | null): void {
  usageReporter = report
}

export function reportUsage(name: string): void {
  usageReporter?.(name)
}
