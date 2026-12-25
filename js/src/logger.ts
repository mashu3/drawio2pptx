/** Collects messages about what could not be drawn as in draw.io. */
export class ConversionLogger {
  readonly warnings: string[] = [];

  warn(message: string): void {
    this.warnings.push(message);
  }
}
