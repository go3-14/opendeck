/**
 * Turns mouse-wheel / trackpad scrolling into "one step per flick".
 *
 * Feed it wheel deltas; it returns 1 (next), -1 (previous) or 0 (nothing yet).
 * Tiny deltas are accumulated until they pass a threshold. After a step it ignores
 * wheel input until the gesture goes idle (no event for `idleResetMs`), and for at
 * least `cooldownMs`, so a trackpad's momentum scrolling, which can keep sending
 * events for over a second, moves one slide and not several.
 */
export function createWheelNav({ threshold = 40, cooldownMs = 320, idleResetMs = 200 } = {}) {
  let acc = 0
  let lastEvent = -Infinity
  let lockedAt: number | null = null

  return (deltaY: number, now = performance.now()): 1 | -1 | 0 => {
    const idle = now - lastEvent > idleResetMs
    lastEvent = now
    if (lockedAt !== null) {
      // Still the gesture (or its momentum) that made the last step.
      if (!idle || now - lockedAt < cooldownMs) return 0
      lockedAt = null
    }
    // A pause, or a change of direction, starts a fresh gesture.
    if (idle || Math.sign(deltaY) !== Math.sign(acc)) acc = 0
    acc += deltaY
    if (Math.abs(acc) < threshold) return 0
    const direction = acc > 0 ? 1 : -1
    acc = 0
    lockedAt = now
    return direction
  }
}
