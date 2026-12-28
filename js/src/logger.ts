/** Collects messages about what could not be drawn as in draw.io. */
export class ConversionLogger {
  readonly warnings: string[] = [];

  warn(message: string): void {
    // With control characters, a diagram could change what a terminal shows
    this.warnings.push(message.replace(/[\x00-\x1f\x7f-\x9f]+/g, " "));
  }
}
