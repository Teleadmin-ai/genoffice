import { describe, expect, it } from 'vitest'

import { chipMenuTop } from '../src/renderer/PivotFieldPane'

describe('chipMenuTop', () => {
  it('opens under the chip when the menu fits in the window', () => {
    expect(chipMenuTop({ y: 300, above: 278 }, 200, 720)).toBe(300)
  })

  it('flips above a chip that sits low in the pane (Rows / Values)', () => {
    // a 200px menu under a chip ending at 600 would end at 800 > 720
    expect(chipMenuTop({ y: 600, above: 578 }, 200, 720)).toBe(378)
  })

  it('never goes past the top edge of a very short window', () => {
    expect(chipMenuTop({ y: 150, above: 128 }, 400, 300)).toBe(4)
  })
})
