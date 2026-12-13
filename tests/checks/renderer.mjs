// Renderer: what the fixture deck's slides look like on the main canvas (pixels).
import { check, countColour, near, openFixture, pixel, showSlide } from '../harness.mjs'

export default async function renderer() {
  try {
    const { page, problems } = await openFixture()
    check('fixture opens with 8 slides', (await page.locator('aside button[aria-label^="Slide"]').count()) === 8)

    const slide = (n) => showSlide(page, n)
    const expectPixel = async (n, x, y, want, label, tol) => {
      const got = await pixel(page, x, y)
      check(`slide ${n}: ${label}`, near(got, want, tol), `got ${got}, want ${want}`)
    }

    await slide(1)
    await expectPixel(1, 480, 525, [237, 125, 49], 'master strip drawn behind the slide')
    await expectPixel(1, 5, 200, [68, 114, 196], 'layout bar drawn behind the slide')
    await slide(2)
    await expectPixel(2, 180, 252, [68, 114, 196], 'group child scaled 3x (blue square)')
    await expectPixel(2, 396, 252, [112, 173, 71], 'group child scaled 3x (green circle)')
    await slide(3)
    await expectPixel(3, 180, 237, [255, 0, 0], 'picture cropped to its red quadrant', 30)
    await slide(4)
    await expectPixel(4, 10, 200, [17, 17, 17], 'colour-map override gives a dark background')
    await slide(5)
    await expectPixel(5, 205, 187, [220, 60, 60], 'large picture drawn', 45)
    await slide(6)
    await expectPixel(6, 162, 234, [255, 0, 0], 'static view shows every animated shape (red)')
    await expectPixel(6, 666, 234, [0, 112, 192], 'static view shows every animated shape (blue)')
    await slide(7)
    await expectPixel(7, 648, 240, [0, 176, 240], 'freeform shape filled')
    await expectPixel(7, 580, 255, [255, 255, 255], 'freeform corner is cut away')
    await expectPixel(7, 300, 320, [68, 114, 196], 'table style header fill')
    await expectPixel(7, 275, 130, [197, 90, 17], 'SmartArt fallback drawing') // a corner of "Step B", clear of its text
    const shadow = await pixel(page, 130, 427)
    check('slide 7: drop shadow below the rectangle', shadow.every((v) => v < 235), `got ${shadow}`)
    await slide(8)
    check('slide 8: column chart bars drawn', (await countColour(page, [29, 115, 317, 375], [255, 0, 0])) > 1500)
    check('slide 8: pie slices drawn', (await countColour(page, [648, 115, 936, 375], [255, 192, 0])) > 3000)
    check('slide 8: no "not supported" badge', (await countColour(page, [0, 100, 960, 400], [249, 115, 22], 4)) === 0)

    check('no console errors or warnings on the fixture deck', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('fixture deck run', false, err.message)
  }
}
