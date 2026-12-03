import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, it, mock, spyOn } from 'bun:test';
import type { SlideDisplayList } from '@betteroffice/pptx';
import { PeerlessPresentationOverlay } from './PeerlessPresentationOverlay';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor } = await import(
  '@testing-library/react'
);
afterEach(cleanup);
afterAll(async () => {
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

const frame = (assetId: string): SlideDisplayList => ({
  contractVersion: 1,
  width: 320,
  height: 180,
  primitives: [
    {
      kind: 'image',
      name: 'Test image',
      assetId,
      objectId: 1,
      x: 0,
      y: 0,
      w: 320,
      h: 180,
    },
  ],
});

it('only presents the latest slide when an earlier image resolves late', async () => {
  const images = [{}, {}] as CanvasImageSource[];
  let finishFirst: (image: CanvasImageSource) => void = () => {};
  const pending = new Promise<CanvasImageSource>((resolve) => {
    finishFirst = resolve;
  });
  const draws = new Map<HTMLCanvasElement, unknown[][]>();
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(
    function (this: HTMLCanvasElement) {
      const calls: unknown[][] = [];
      draws.set(this, calls);
      return new Proxy(
        {},
        {
          get: (_target, key) =>
            key === 'drawImage' ? (...args: unknown[]) => calls.push(args) : () => {},
        }
      ) as CanvasRenderingContext2D;
    } as unknown as typeof HTMLCanvasElement.prototype.getContext
  );
  const released = [mock(() => {}), mock(() => {})];
  const frameSource = async (index: number) => ({
    frame: frame(String(index)), resolveImage: (id: string) => id === '0' ? pending : images[1],
    release: released[index],
  });
  const errors: unknown[] = [];
  try {
    const view = render(
      <PeerlessPresentationOverlay
        frameSource={frameSource}
        slideCount={2}
        startIndex={0}
        label="Presentation"
        counterLabel={(current, total) => `${current} / ${total}`}
        exitLabel="Exit"
        previousLabel="Previous"
        nextLabel="Next"
        onExit={() => {}}
        onError={(error) => errors.push(error)}
      />
    );
    const displayed = view.container.querySelector('canvas')!;
    await waitFor(() => expect(draws.size).toBeGreaterThan(0));
    fireEvent.click(view.getByRole('button', { name: 'Next' }));
    await waitFor(() => expect(draws.get(displayed)?.length).toBe(1));
    const painted = draws.get(displayed)![0][0] as HTMLCanvasElement;
    expect(draws.get(painted)?.[0][0]).toBe(images[1]);
    await act(async () => {
      finishFirst(images[0]);
      await pending;
    });
    expect(draws.get(displayed)?.length).toBe(1);
    expect(view.getByText('2 / 2')).toBeTruthy();
    expect(errors).toEqual([]);
    expect(released[0]).toHaveBeenCalledTimes(1);
    expect(released[1]).toHaveBeenCalledTimes(1);
  } finally {
    context.mockRestore();
  }
});

it('clamps navigation after slides are deleted and restores keyboard focus on exit', async () => {
  const focusTarget = document.createElement('button');
  document.body.append(focusTarget);
  focusTarget.focus();
  const layouts: number[] = [];
  const frameSource = async (index: number) => {
    layouts.push(index);
    return { frame: { ...frame(''), primitives: [] }, resolveImage: () => null, release: () => {} };
  };
  let exits = 0;
  const props = {
    frameSource,
    slideCount: 3,
    startIndex: 2,
    label: 'Presentation',
    counterLabel: (current: number, total: number) => `${current} / ${total}`,
    exitLabel: 'Exit',
    previousLabel: 'Previous',
    nextLabel: 'Next',
    onExit: () => {
      exits++;
    },
    onError: () => {},
  };
  const view = render(<PeerlessPresentationOverlay {...props} />);
  expect(layouts).toContain(2);
  expect(view.getByText('3 / 3')).toBeTruthy();
  view.rerender(<PeerlessPresentationOverlay {...props} slideCount={1} />);
  expect(view.getByText('1 / 1')).toBeTruthy();
  expect((view.getByRole('button', { name: 'Next' }) as HTMLButtonElement).disabled).toBe(
    true
  );
  const dialog = view.getByRole('dialog');
  fireEvent.keyDown(dialog, { key: 'Escape' });
  expect(exits).toBe(1);
  view.unmount();
  expect(document.activeElement).toBe(focusTarget);
  focusTarget.remove();
});

const linked = (): SlideDisplayList => ({
  contractVersion: 1,
  width: 320,
  height: 180,
  primitives: [{
    kind: 'textBox', objectId: 1, shapeId: 'text', storyId: 'story', x: 0, y: 0, w: 320, h: 180, anchor: 'top',
    paragraphs: [{ level: 0, runs: [{ text: 'Site Last', fontFamily: 'Arial', fontSizePt: 15, color: '#000000' }],
      links: [{ start: 0, end: 4, target: { kind: 'url', href: 'https://example.com/' } },
        { start: 5, end: 9, target: { kind: 'slideId', slideId: 'slide:c' } }] }],
    lines: [{ x: 0, y: 10, width: 90, height: 20, baseline: 26, start: 0, end: 9,
      runs: [['Site', 0, 0, 40], [' ', 4, 40, 10], ['Last', 5, 50, 40]].map(([text, start, x, width]) => ({
        text: text as string, start: start as number, end: (start as number) + (text as string).length, x: x as number,
        width: width as number, fontId: 0, fontFamily: 'Arial', fontSizePx: 20, bold: false, italic: false,
        underline: false, color: '#000000', glyphs: [] })),
      caretStops: [] }],
  }],
} as SlideDisplayList);

it('follows slide links in the slideshow and leaves addresses to a new tab', async () => {
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(
    (() => new Proxy({}, { get: () => () => {} })) as unknown as typeof HTMLCanvasElement.prototype.getContext);
  try {
    const view = render(
      <PeerlessPresentationOverlay
        frameSource={async () => ({ frame: linked(), resolveImage: () => null, release: () => {} })}
        slideIndex={(slideId) => ['slide:a', 'slide:b', 'slide:c'].indexOf(slideId)}
        slideCount={3}
        startIndex={0}
        label="Presentation"
        counterLabel={(current, total) => `${current} / ${total}`}
        exitLabel="Exit"
        previousLabel="Previous"
        nextLabel="Next"
        onExit={() => {}}
        onError={() => {}}
      />
    );
    await waitFor(() => expect(view.getAllByTestId('pptx-slideshow-link').length).toBe(2));
    const [site, last] = view.getAllByTestId('pptx-slideshow-link');
    expect(site!.getAttribute('href')).toBe('https://example.com/');
    expect(site!.getAttribute('target')).toBe('_blank');
    expect(site!.getAttribute('rel')).toBe('noopener noreferrer');
    const opened = fireEvent.click(site!);
    expect(opened).toBe(true);
    expect(view.getByText('1 / 3')).toBeTruthy();
    expect(last!.getAttribute('href')).toBe('#');
    expect(fireEvent.click(last!)).toBe(false);
    await waitFor(() => expect(view.getByText('3 / 3')).toBeTruthy());
  } finally {
    context.mockRestore();
  }
});

it('drops the links of the slide it leaves before the next one paints', async () => {
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(
    (() => new Proxy({}, { get: () => () => {} })) as unknown as typeof HTMLCanvasElement.prototype.getContext);
  try {
    const view = render(
      <PeerlessPresentationOverlay
        frameSource={(index) => index === 0 ? Promise.resolve({ frame: linked(), resolveImage: () => null, release: () => {} })
          : new Promise(() => {})}
        slideIndex={(slideId) => ['slide:a', 'slide:b', 'slide:c'].indexOf(slideId)}
        slideCount={3}
        startIndex={0}
        label="Presentation"
        counterLabel={(current, total) => `${current} / ${total}`}
        exitLabel="Exit"
        previousLabel="Previous"
        nextLabel="Next"
        onExit={() => {}}
        onError={() => {}}
      />
    );
    await waitFor(() => expect(view.getAllByTestId('pptx-slideshow-link').length).toBe(2));
    fireEvent.click(view.getAllByTestId('pptx-slideshow-link')[1]!);
    await waitFor(() => expect(view.getByText('3 / 3')).toBeTruthy());
    expect(view.queryAllByTestId('pptx-slideshow-link')).toHaveLength(0);
  } finally {
    context.mockRestore();
  }
});
