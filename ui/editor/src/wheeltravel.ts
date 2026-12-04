/*
 * A STEP PER NOTCH OF TRAVEL, NOT PER EVENT.
 *
 * A mouse wheel sends one event a notch, about 100 pixels of delta. A touchpad pinch, or two
 * fingers with Ctrl held, sends the same travel as dozens of events a few pixels each, and a
 * zoom step for every one of them ran the code from 100% to an end of its range in one gesture.
 * The travel is added up here and a step is answered each time it passes most of a notch, so a
 * wheel still steps on every click and a pinch steps as the fingers move. Turning round, or
 * pausing, starts the count again.
 *
 * Pure, so the rule is tested by calling it: test/wheeltravel.mjs.
 */

/** Pixels of wheel travel that make one step. Under a notch, so a notch never falls short. */
export const TRAVEL_FOR_STEP = 60;

/** A wheel event later than this after the last one starts a new gesture. */
export const GESTURE_GAP_MS = 400;

/** What a wheel event carries that the rule reads. */
export interface WheelTravel {
  deltaY: number;

  /** WheelEvent.deltaMode: 0 pixels, 1 lines, 2 pages. */
  deltaMode: number;

  /** Milliseconds, on any clock that only goes forward. */
  timeStamp: number;
}

/**
 * Answers, for each wheel event in turn, the step it completes: -1 for travel up (a negative
 * delta), 1 for travel down, 0 while the gesture has not travelled far enough yet.
 */
export function wheelStepper(): (event: WheelTravel) => -1 | 0 | 1 {
  let travelled = 0;
  let lastAt = Number.NEGATIVE_INFINITY;

  return (event) => {
    if (event.deltaY === 0 || !Number.isFinite(event.deltaY)) {
      return 0;
    }

    // Lines and pages are whole notches already.
    const delta = event.deltaMode === 0 ? event.deltaY : Math.sign(event.deltaY) * TRAVEL_FOR_STEP;
    if (event.timeStamp - lastAt > GESTURE_GAP_MS || Math.sign(delta) !== Math.sign(travelled)) {
      travelled = 0;
    }

    lastAt = event.timeStamp;
    travelled += delta;
    if (Math.abs(travelled) < TRAVEL_FOR_STEP) {
      return 0;
    }

    const step = travelled < 0 ? -1 : 1;
    travelled = 0;
    return step;
  };
}
