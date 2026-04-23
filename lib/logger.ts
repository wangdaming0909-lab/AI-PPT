import { GenerationLogEntry } from "./types";

type LogLevel = GenerationLogEntry["level"];

export class TaskLogger {
  private readonly entries: GenerationLogEntry[] = [];

  private push(level: LogLevel, stage: string, message: string, data?: unknown) {
    this.entries.push({
      id: `${Date.now()}_${this.entries.length + 1}`,
      ts: new Date().toISOString(),
      level,
      stage,
      message,
      data
    });
  }

  info(stage: string, message: string, data?: unknown) {
    this.push("info", stage, message, data);
  }

  warn(stage: string, message: string, data?: unknown) {
    this.push("warn", stage, message, data);
  }

  error(stage: string, message: string, data?: unknown) {
    this.push("error", stage, message, data);
  }

  toJSON() {
    return [...this.entries];
  }
}
