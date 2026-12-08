export interface TerminalPollScheduler {
  setInterval(callback: () => void, delayMs: number): unknown;
  clearInterval(handle: unknown): void;
  setTimeout(callback: () => void, delayMs: number): unknown;
  clearTimeout(handle: unknown): void;
}

type Burst = {
  callback: () => void;
  interval: unknown;
  expiration: unknown;
};

const defaultScheduler: TerminalPollScheduler = {
  setInterval: (callback, delayMs) => setInterval(callback, delayMs),
  clearInterval: handle => clearInterval(handle as ReturnType<typeof setInterval>),
  setTimeout: (callback, delayMs) => setTimeout(callback, delayMs),
  clearTimeout: handle => clearTimeout(handle as ReturnType<typeof setTimeout>),
};

export class TerminalPollBursts {
  private readonly bursts = new Map<string, Burst>();

  constructor(
    private readonly scheduler: TerminalPollScheduler = defaultScheduler,
    private readonly intervalMs = 500,
    private readonly durationMs = 10_000,
  ) {}

  startOrExtend(projectDir: string, callback: () => void): void {
    const current = this.bursts.get(projectDir);
    if (current) {
      current.callback = callback;
      this.scheduler.clearTimeout(current.expiration);
      current.expiration = this.scheduler.setTimeout(() => this.stop(projectDir), this.durationMs);
      return;
    }

    const burst: Burst = {
      callback,
      interval: undefined,
      expiration: undefined,
    };
    burst.interval = this.scheduler.setInterval(() => burst.callback(), this.intervalMs);
    burst.expiration = this.scheduler.setTimeout(() => this.stop(projectDir), this.durationMs);
    this.bursts.set(projectDir, burst);
  }

  stop(projectDir: string): void {
    const burst = this.bursts.get(projectDir);
    if (!burst) return;
    this.scheduler.clearInterval(burst.interval);
    this.scheduler.clearTimeout(burst.expiration);
    this.bursts.delete(projectDir);
  }

  stopAll(): void {
    for (const projectDir of this.bursts.keys()) this.stop(projectDir);
  }
}
