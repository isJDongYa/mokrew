/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { Buffer } from './buffer.js';

export type AppEvent = { type: string; [key: string]: unknown };
export type Command<E extends AppEvent = AppEvent> = () => E | E[] | Command<E> | Command<E>[] | Promise<E | E[] | Command<E> | Command<E>[] | void> | void;
export type Dispatchable<E extends AppEvent = AppEvent> = E | E[] | Command<E> | Command<E>[];
export type RuntimeEventPriority = 'input' | 'normal' | 'background';
export type FramePriority = 'input' | 'normal' | 'immediate';
export type RuntimeLifecycleState = 'idle' | 'running' | 'paused' | 'stopped' | 'disposed';

export interface EventLoopOptions<S, E extends AppEvent = AppEvent> {
  state: S;
  update: (state: S, event: E) => [S, Command<E>?] | [S] | S;
  view: (state: S) => Buffer;
}

export class EventLoop<S, E extends AppEvent = AppEvent> {
  state: S;

  constructor(private readonly options: EventLoopOptions<S, E>) {
    this.state = options.state;
  }

  async dispatch(input: Dispatchable<E>): Promise<void> {
    const initial = await resolveDispatchable(input);
    await this.processEvents(initial.events, initial.commands);
  }

  view(): Buffer {
    return this.options.view(this.state);
  }

  private async processEvents(events: E[], commands: Command<E>[]): Promise<void> {
    const deferredCommands = [...commands];

    for (const event of events) {
      const result = this.options.update(this.state, event);
      if (Array.isArray(result)) {
        this.state = result[0];
        if (result[1]) deferredCommands.push(result[1]);
      } else {
        this.state = result;
      }
    }

    const nextEvents: E[] = [];
    const nextCommands: Command<E>[] = [];
    for (const command of deferredCommands) {
      const resolved = await resolveDispatchable(command);
      nextEvents.push(...resolved.events);
      nextCommands.push(...resolved.commands);
    }

    if (nextEvents.length > 0 || nextCommands.length > 0) {
      await this.processEvents(nextEvents, nextCommands);
    }
  }
}

export interface RuntimeEventQueueOptions<E = AppEvent> {
  collapse?: (previous: E, next: E) => E | null;
}

export interface EnqueueRuntimeEventOptions {
  priority?: RuntimeEventPriority;
}

export class RuntimeEventQueue<E = AppEvent> {
  private readonly inputEvents: E[] = [];
  private readonly normalEvents: E[] = [];
  private readonly backgroundEvents: E[] = [];
  private collapsedEvents = 0;

  constructor(private readonly options: RuntimeEventQueueOptions<E> = {}) {
  }

  get size(): number {
    return this.inputEvents.length + this.normalEvents.length + this.backgroundEvents.length;
  }

  get collapsedCount(): number {
    return this.collapsedEvents;
  }

  enqueue(event: E, options: EnqueueRuntimeEventOptions = {}): void {
    const queue = this.queueForPriority(options.priority ?? 'normal');
    const last = queue[queue.length - 1];
    if (last && this.options.collapse) {
      const collapsed = this.options.collapse(last, event);
      if (collapsed) {
        queue[queue.length - 1] = collapsed;
        this.collapsedEvents += 1;
        return;
      }
    }
    queue.push(event);
  }

  enqueueMany(events: readonly E[], options: EnqueueRuntimeEventOptions = {}): void {
    for (const event of events) {
      this.enqueue(event, options);
    }
  }

  drain(limit = Number.POSITIVE_INFINITY): E[] {
    const drained: E[] = [];
    const take = (queue: E[]) => {
      if (drained.length < limit) {
        for (const event of queue.splice(0, Math.ceil(limit - drained.length))) drained.push(event);
      }
    };
    take(this.inputEvents);
    take(this.normalEvents);
    take(this.backgroundEvents);
    return drained;
  }

  clear(): void {
    this.inputEvents.length = 0;
    this.normalEvents.length = 0;
    this.backgroundEvents.length = 0;
  }

  private queueForPriority(priority: RuntimeEventPriority): E[] {
    if (priority === 'input') return this.inputEvents;
    if (priority === 'background') return this.backgroundEvents;
    return this.normalEvents;
  }
}

export interface RequestFrameOptions {
  priority?: FramePriority;
  reason?: string;
}

type TimerHandle = ReturnType<typeof globalThis.setTimeout> | number | string | (() => void);
interface TimerOptions {
  setTimer?: (callback: () => void, delayMs: number) => TimerHandle;
  clearTimer?: (timer: TimerHandle) => void;
}

function startTimer(options: TimerOptions, callback: () => void, delayMs: number): TimerHandle {
  const handle = options.setTimer?.(callback, delayMs);
  if (handle != null) return handle;
  if (typeof globalThis.setTimeout !== 'function') throw new Error('A timer implementation is required');
  return globalThis.setTimeout(callback, delayMs);
}

function stopTimer(options: TimerOptions, handle: TimerHandle) {
  if (options.clearTimer) options.clearTimer(handle);
  else if (typeof handle !== 'function') globalThis.clearTimeout?.(handle);
}

export interface FrameSchedulerOptions extends TimerOptions {
  maxFps?: number;
  render: () => void | Promise<void>;
  onError?: (error: unknown) => void;
  now?: () => number;
}

export class FrameScheduler {
  private dirty = false;
  private disposed = false;
  private rendering = false;
  private scheduledTimer: TimerHandle | null = null;
  private lastFrameAt = 0;
  private readonly frameIntervalMs: number;

  constructor(private readonly options: FrameSchedulerOptions) {
    const maxFps = Math.max(1, options.maxFps ?? 30);
    this.frameIntervalMs = 1000 / maxFps;
  }

  get isDirty(): boolean {
    return this.dirty;
  }

  get hasScheduledFrame(): boolean {
    return this.scheduledTimer !== null;
  }

  requestFrame(options: RequestFrameOptions = {}): void {
    if (this.disposed) return;
    this.dirty = true;
    if (options.priority === 'input' || options.priority === 'immediate') {
      this.flush();
      return;
    }
    this.schedule();
  }

  flush(): void {
    if (this.disposed || !this.dirty || this.rendering) {
      return;
    }
    this.clearScheduledFrame();
    this.dirty = false;
    this.rendering = true;
    this.lastFrameAt = this.now();
    try {
      const result = this.options.render();
      if (isPromiseLike(result)) {
        void result
          .catch((error: unknown) => this.options.onError?.(error))
          .finally(() => {
            this.rendering = false;
            if (this.dirty) this.schedule();
          });
        return;
      }
    } catch (error) {
      this.options.onError?.(error);
    }
    this.rendering = false;
    if (this.dirty) this.schedule();
  }

  dispose(): void {
    this.disposed = true;
    this.dirty = false;
    this.clearScheduledFrame();
  }

  private schedule(): void {
    if (this.disposed || this.scheduledTimer !== null || this.rendering) {
      return;
    }
    const elapsed = this.lastFrameAt > 0 ? this.now() - this.lastFrameAt : this.frameIntervalMs;
    const delayMs = Math.max(0, this.frameIntervalMs - elapsed);
    this.scheduledTimer = startTimer(this.options, () => {
      this.scheduledTimer = null;
      this.flush();
    }, delayMs);
  }

  private clearScheduledFrame(): void {
    if (this.scheduledTimer === null) {
      return;
    }
    stopTimer(this.options, this.scheduledTimer);
    this.scheduledTimer = null;
  }

  private now(): number {
    return this.options.now?.() ?? Date.now();
  }
}

export interface RuntimeLoopMetrics {
  eventsQueued: number;
  eventsProcessed: number;
  eventsCoalesced: number;
  framesRequested: number;
  framesRendered: number;
  lastRenderDurationMs: number;
  lastUpdateDurationMs: number;
  maxQueueSize: number;
  queueSize: number;
  tasksStarted: number;
  tasksCompleted: number;
  tasksFailed: number;
  tasksCancelled: number;
  activeTasks: number;
  timersStarted: number;
  timersFired: number;
  timersCancelled: number;
  activeTimers: number;
}

export interface RuntimeLoopContext<E extends AppEvent = AppEvent> {
  dispatch: (event: E | readonly E[], options?: EnqueueRuntimeEventOptions) => void;
  requestFrame: (options?: RequestFrameOptions) => void;
  startTask: (task: RuntimeTaskEffect<E>) => string;
  cancelTask: (taskId: string) => void;
  setTimer: (timer: RuntimeTimerEffect<E>) => void;
  cancelTimer: (timerId: string) => void;
  readonly lifecycle: RuntimeLifecycleState;
  readonly metrics: RuntimeLoopMetrics;
}

export interface RuntimeTaskSignal {
  readonly cancelled: boolean;
  onCancel(callback: () => void): () => void;
}

export interface RuntimeTaskContext<E extends AppEvent = AppEvent> {
  taskId: string;
  signal: RuntimeTaskSignal;
  dispatch: (event: E | readonly E[], options?: EnqueueRuntimeEventOptions) => void;
}

export interface RuntimeTaskEffect<E extends AppEvent = AppEvent> {
  kind: 'task';
  id?: string;
  cancelPrevious?: boolean;
  priority?: RuntimeEventPriority;
  run: (context: RuntimeTaskContext<E>) => E | readonly E[] | Promise<E | readonly E[] | void> | void;
  onError?: (error: unknown) => E | readonly E[] | void;
}

export interface RuntimeTimerEffect<E extends AppEvent = AppEvent> {
  kind: 'timer';
  id: string;
  delayMs: number;
  repeat?: boolean;
  priority?: RuntimeEventPriority;
  event: E | (() => E);
}

export type RuntimeEffect<E extends AppEvent = AppEvent> =
  | { kind: 'event'; event: E | readonly E[]; priority?: RuntimeEventPriority }
  | { kind: 'batch'; effects: readonly RuntimeEffect<E>[] }
  | { kind: 'request-frame'; priority?: FramePriority; reason?: string }
  | { kind: 'cancel-task'; taskId: string }
  | { kind: 'cancel-timer'; timerId: string }
  | { kind: 'stop' }
  | RuntimeTaskEffect<E>
  | RuntimeTimerEffect<E>;

export type RuntimeUpdateResult<S, E extends AppEvent = AppEvent> =
  | S
  | [S]
  | [S, RuntimeEffect<E> | readonly RuntimeEffect<E>[]]
  | {
    state: S;
    effects?: RuntimeEffect<E> | readonly RuntimeEffect<E>[];
    render?: boolean;
    framePriority?: FramePriority;
  };

export interface RuntimeLoopOptions<S, E extends AppEvent = AppEvent> extends TimerOptions {
  state: S;
  update: (state: S, event: E, context: RuntimeLoopContext<E>) => RuntimeUpdateResult<S, E>;
  render: (state: S, context: RuntimeLoopContext<E>) => void | Promise<void>;
  eventPriority?: (event: E) => RuntimeEventPriority;
  collapseEvents?: (previous: E, next: E) => E | null;
  maxFps?: number;
  maxEventsPerDrain?: number;
  renderOnStart?: boolean;
  onError?: (error: unknown) => void;
  now?: () => number;
}

interface RuntimeTaskRecord {
  id: string;
  signal: RuntimeTaskSignalController;
}

interface RuntimeTimerRecord<E extends AppEvent = AppEvent> {
  effect: RuntimeTimerEffect<E>;
  handle: TimerHandle;
}

export class RuntimeLoop<S, E extends AppEvent = AppEvent> {
  state: S;

  private lifecycleState: RuntimeLifecycleState = 'idle';
  private processing = false;
  private taskSequence = 0;
  private readonly queue: RuntimeEventQueue<E>;
  private readonly scheduler: FrameScheduler;
  private readonly tasks = new Map<string, RuntimeTaskRecord>();
  private readonly timers = new Map<string, RuntimeTimerRecord<E>>();
  private readonly metricState: RuntimeLoopMetrics = {
    eventsQueued: 0,
    eventsProcessed: 0,
    eventsCoalesced: 0,
    framesRequested: 0,
    framesRendered: 0,
    lastRenderDurationMs: 0,
    lastUpdateDurationMs: 0,
    maxQueueSize: 0,
    queueSize: 0,
    tasksStarted: 0,
    tasksCompleted: 0,
    tasksFailed: 0,
    tasksCancelled: 0,
    activeTasks: 0,
    timersStarted: 0,
    timersFired: 0,
    timersCancelled: 0,
    activeTimers: 0,
  };

  constructor(private readonly options: RuntimeLoopOptions<S, E>) {
    this.state = options.state;
    this.queue = new RuntimeEventQueue<E>({
      ...optionalField('collapse', options.collapseEvents),
    });
    this.scheduler = new FrameScheduler({
      ...optionalField('maxFps', options.maxFps),
      render: () => this.renderFrame(),
      onError: (error) => this.options.onError?.(error),
      ...optionalField('now', options.now),
      ...optionalField('setTimer', options.setTimer),
      ...optionalField('clearTimer', options.clearTimer),
    });
  }

  get lifecycle(): RuntimeLifecycleState {
    return this.lifecycleState;
  }

  get metrics(): RuntimeLoopMetrics {
    this.syncMetricCounts();
    return { ...this.metricState };
  }

  start(): void {
    if (this.lifecycleState === 'disposed') {
      return;
    }
    this.lifecycleState = 'running';
    if (this.options.renderOnStart) {
      this.requestFrame({ priority: 'immediate', reason: 'start' });
    }
    this.processPendingEvents();
  }

  pause(): void {
    if (this.lifecycleState === 'running') {
      this.lifecycleState = 'paused';
    }
  }

  resume(): void {
    if (this.lifecycleState !== 'paused') {
      return;
    }
    this.lifecycleState = 'running';
    this.processPendingEvents();
  }

  stop(): void {
    if (this.lifecycleState === 'disposed') {
      return;
    }
    this.lifecycleState = 'stopped';
    this.queue.clear();
    for (const taskId of Array.from(this.tasks.keys())) {
      this.cancelTask(taskId);
    }
    for (const timerId of Array.from(this.timers.keys())) {
      this.cancelTimer(timerId);
    }
    this.scheduler.dispose();
    this.syncMetricCounts();
  }

  dispose(): void {
    if (this.lifecycleState === 'disposed') {
      return;
    }
    this.stop();
    this.lifecycleState = 'disposed';
  }

  dispatch(event: E, options: EnqueueRuntimeEventOptions = {}): void {
    this.dispatchMany([event], options);
  }

  dispatchMany(events: readonly E[], options: EnqueueRuntimeEventOptions = {}): void {
    if (this.lifecycleState === 'disposed' || this.lifecycleState === 'stopped') {
      return;
    }
    for (const event of events) {
      const priority = options.priority ?? this.options.eventPriority?.(event) ?? 'normal';
      this.queue.enqueue(event, { priority });
      this.metricState.eventsQueued += 1;
    }
    this.syncMetricCounts();
    this.processPendingEvents();
  }

  requestFrame(options: RequestFrameOptions = {}): void {
    if (this.lifecycleState === 'disposed' || this.lifecycleState === 'stopped') {
      return;
    }
    this.metricState.framesRequested += 1;
    this.scheduler.requestFrame(options);
  }

  startTask(effect: RuntimeTaskEffect<E>): string {
    if (this.lifecycleState === 'disposed' || this.lifecycleState === 'stopped') {
      return effect.id ?? `task-${this.taskSequence + 1}`;
    }
    const taskId = effect.id ?? `task-${++this.taskSequence}`;
    if (effect.cancelPrevious && this.tasks.has(taskId)) {
      this.cancelTask(taskId);
    }
    const signal = new RuntimeTaskSignalController();
    this.tasks.set(taskId, { id: taskId, signal });
    this.metricState.tasksStarted += 1;
    this.syncMetricCounts();

    const context: RuntimeTaskContext<E> = {
      taskId,
      signal,
      dispatch: (event, options) => this.dispatchResolvedEvents(event, options),
    };

    void Promise.resolve()
      .then(() => effect.run(context))
      .then((result) => {
        if (signal.cancelled) {
          return;
        }
        this.tasks.delete(taskId);
        this.metricState.tasksCompleted += 1;
        this.syncMetricCounts();
        this.dispatchResolvedEvents(result, { priority: effect.priority ?? 'background' });
      })
      .catch((error: unknown) => {
        if (signal.cancelled) {
          return;
        }
        this.tasks.delete(taskId);
        this.metricState.tasksFailed += 1;
        this.syncMetricCounts();
        if (effect.onError) {
          this.dispatchResolvedEvents(effect.onError(error), { priority: effect.priority ?? 'background' });
          return;
        }
        this.options.onError?.(error);
      });
    return taskId;
  }

  cancelTask(taskId: string): void {
    const task = this.tasks.get(taskId);
    if (!task) {
      return;
    }
    task.signal.cancel();
    this.tasks.delete(taskId);
    this.metricState.tasksCancelled += 1;
    this.syncMetricCounts();
  }

  setTimer(effect: RuntimeTimerEffect<E>): void {
    if (this.lifecycleState === 'disposed' || this.lifecycleState === 'stopped') {
      return;
    }
    this.cancelTimer(effect.id);
    const handle = startTimer(this.options, () => this.fireTimer(effect.id), Math.max(0, effect.delayMs));
    this.timers.set(effect.id, { effect, handle });
    this.metricState.timersStarted += 1;
    this.syncMetricCounts();
  }

  cancelTimer(timerId: string): void {
    const timer = this.timers.get(timerId);
    if (!timer) {
      return;
    }
    stopTimer(this.options, timer.handle);
    this.timers.delete(timerId);
    this.metricState.timersCancelled += 1;
    this.syncMetricCounts();
  }

  private processPendingEvents(): void {
    if (this.lifecycleState !== 'running' || this.processing) {
      return;
    }
    this.processing = true;
    try {
      while (this.queue.size > 0 && this.lifecycleState === 'running') {
        const events = this.queue.drain(this.options.maxEventsPerDrain ?? Number.POSITIVE_INFINITY);
        this.syncMetricCounts();
        for (const event of events) {
          if (this.lifecycleState !== 'running') {
            break;
          }
          const updateStart = this.now();
          const result = this.options.update(this.state, event, this.context());
          this.metricState.lastUpdateDurationMs = Math.max(0, this.now() - updateStart);
          this.metricState.eventsProcessed += 1;
          this.applyUpdateResult(result);
        }
      }
    } finally {
      this.processing = false;
      this.syncMetricCounts();
    }
  }

  private applyUpdateResult(result: RuntimeUpdateResult<S, E>): void {
    let nextState: S;
    let effects: RuntimeEffect<E> | readonly RuntimeEffect<E>[] | undefined;
    let render = false;
    let framePriority: FramePriority = 'normal';

    if (Array.isArray(result)) {
      nextState = result[0];
      effects = result[1];
    } else if (isRuntimeUpdateObject<S, E>(result)) {
      nextState = result.state;
      effects = result.effects;
      render = Boolean(result.render);
      framePriority = result.framePriority ?? 'normal';
    } else {
      nextState = result;
    }

    this.state = nextState;
    this.applyEffects(effects);
    if (render) {
      this.requestFrame({ priority: framePriority });
    }
  }

  private applyEffects(effects: RuntimeEffect<E> | readonly RuntimeEffect<E>[] | undefined): void {
    if (!effects) {
      return;
    }
    const list = 'kind' in effects ? [effects] : effects;
    for (const effect of list) {
      this.applyEffect(effect);
    }
  }

  private applyEffect(effect: RuntimeEffect<E>): void {
    if (effect.kind === 'event') {
      this.dispatchResolvedEvents(effect.event, { ...optionalField('priority', effect.priority) });
      return;
    }
    if (effect.kind === 'batch') {
      this.applyEffects(effect.effects);
      return;
    }
    if (effect.kind === 'request-frame') {
      this.requestFrame(omitUndefined({ priority: effect.priority, reason: effect.reason }));
      return;
    }
    if (effect.kind === 'task') {
      this.startTask(effect);
      return;
    }
    if (effect.kind === 'timer') {
      this.setTimer(effect);
      return;
    }
    if (effect.kind === 'cancel-task') {
      this.cancelTask(effect.taskId);
      return;
    }
    if (effect.kind === 'cancel-timer') {
      this.cancelTimer(effect.timerId);
      return;
    }
    if (effect.kind === 'stop') {
      this.stop();
    }
  }

  private fireTimer(timerId: string): void {
    const timer = this.timers.get(timerId);
    if (!timer || this.lifecycleState === 'disposed' || this.lifecycleState === 'stopped') {
      return;
    }
    if (!timer.effect.repeat) {
      this.timers.delete(timerId);
    }
    this.metricState.timersFired += 1;
    this.syncMetricCounts();
    const event = typeof timer.effect.event === 'function' ? timer.effect.event() : timer.effect.event;
    this.dispatch(event, { priority: timer.effect.priority ?? 'normal' });
    if (timer.effect.repeat && this.timers.has(timerId)) {
      const nextHandle = startTimer(this.options, () => this.fireTimer(timerId), Math.max(0, timer.effect.delayMs));
      this.timers.set(timerId, { ...timer, handle: nextHandle });
      this.syncMetricCounts();
    }
  }

  private renderFrame(): void | Promise<void> {
    const renderStart = this.now();
    const result = this.options.render(this.state, this.context());
    if (isPromiseLike(result)) {
      return result.then(() => {
        this.finishRender(renderStart);
      });
    }
    this.finishRender(renderStart);
  }

  private finishRender(renderStart: number): void {
    this.metricState.framesRendered += 1;
    this.metricState.lastRenderDurationMs = Math.max(0, this.now() - renderStart);
  }

  private dispatchResolvedEvents(
    result: E | readonly E[] | void,
    options: EnqueueRuntimeEventOptions = {},
  ): void {
    if (!result) {
      return;
    }
    if (isEventBatch(result)) {
      this.dispatchMany(result, options);
      return;
    }
    this.dispatch(result, options);
  }

  private context(): RuntimeLoopContext<E> {
    return {
      dispatch: (event, options) => this.dispatchResolvedEvents(event, options),
      requestFrame: (options) => this.requestFrame(options),
      startTask: (task) => this.startTask(task),
      cancelTask: (taskId) => this.cancelTask(taskId),
      setTimer: (timer) => this.setTimer(timer),
      cancelTimer: (timerId) => this.cancelTimer(timerId),
      lifecycle: this.lifecycleState,
      metrics: this.metrics,
    };
  }

  private syncMetricCounts(): void {
    this.metricState.queueSize = this.queue.size;
    this.metricState.eventsCoalesced = this.queue.collapsedCount;
    this.metricState.maxQueueSize = Math.max(this.metricState.maxQueueSize, this.queue.size);
    this.metricState.activeTasks = this.tasks.size;
    this.metricState.activeTimers = this.timers.size;
  }

  private now(): number {
    return this.options.now?.() ?? Date.now();
  }
}

class RuntimeTaskSignalController implements RuntimeTaskSignal {
  private cancelledState = false;
  private readonly callbacks: Array<() => void> = [];

  get cancelled(): boolean {
    return this.cancelledState;
  }

  onCancel(callback: () => void): () => void {
    if (this.cancelledState) {
      callback();
      return () => {};
    }
    this.callbacks.push(callback);
    return () => {
      const index = this.callbacks.indexOf(callback);
      if (index >= 0) {
        this.callbacks.splice(index, 1);
      }
    };
  }

  cancel(): void {
    if (this.cancelledState) {
      return;
    }
    this.cancelledState = true;
    const callbacks = this.callbacks.splice(0);
    for (const callback of callbacks) {
      callback();
    }
  }
}

export function message<E extends AppEvent>(event: E): Command<E> {
  return () => event;
}

export function batch<E extends AppEvent>(...commands: Command<E>[]): Command<E> {
  return () => commands;
}

export function sequence<E extends AppEvent>(...commands: Command<E>[]): Command<E> {
  return async () => {
    const events: E[] = [];
    for (const command of commands) {
      const resolved = await resolveDispatchable(command);
      events.push(...resolved.events);
    }
    return events;
  };
}

function isEventBatch<E extends AppEvent>(value: E | readonly E[]): value is readonly E[] {
  return Array.isArray(value);
}

async function resolveDispatchable<E extends AppEvent>(
  input: Dispatchable<E> | void,
): Promise<{ events: E[]; commands: Command<E>[] }> {
  const events: E[] = [];
  const commands: Command<E>[] = [];

  if (!input) return { events, commands };
  if (Array.isArray(input)) {
    for (const item of input) {
      if (typeof item === 'function') commands.push(item);
      else events.push(item);
    }
    return { events, commands };
  }
  if (typeof input === 'function') {
    const result = await input();
    return resolveDispatchable<E>(result);
  }
  events.push(input);
  return { events, commands };
}

function isRuntimeUpdateObject<S, E extends AppEvent>(
  value: RuntimeUpdateResult<S, E>,
): value is {
  state: S;
  effects?: RuntimeEffect<E> | readonly RuntimeEffect<E>[];
  render?: boolean;
  framePriority?: FramePriority;
} {
  return Boolean(
    value
    && typeof value === 'object'
    && !Array.isArray(value)
    && 'state' in value
    && ('effects' in value || 'render' in value || 'framePriority' in value),
  );
}

function isPromiseLike(value: unknown): value is Promise<unknown> {
  return value !== null && (typeof value === 'object' || typeof value === 'function')
    && 'then' in value && typeof value.then === 'function';
}
