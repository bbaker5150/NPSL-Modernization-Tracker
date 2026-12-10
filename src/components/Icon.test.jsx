import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, beforeEach, expect, it } from 'vitest';
import { Icon, iconNames } from './Icon';

globalThis.IS_REACT_ACT_ENVIRONMENT = true;

// Firepit 9.2 can block or strip markup injected with innerHTML, which once
// left every icon (the theme toggle included) as an empty <svg>. Render every
// icon with innerHTML disabled to prove the shapes do not depend on it.
let restore;
let host;
let root;

beforeEach(() => {
  const descriptor = Object.getOwnPropertyDescriptor(Element.prototype, 'innerHTML');
  Object.defineProperty(Element.prototype, 'innerHTML', {
    ...descriptor,
    set() { throw new TypeError('innerHTML is blocked by the host policy'); },
  });
  restore = () => Object.defineProperty(Element.prototype, 'innerHTML', descriptor);
  host = document.createElement('div');
  document.body.append(host);
  root = createRoot(host);
});

afterEach(() => {
  act(() => root.unmount());
  host.remove();
  restore();
});

it('draws every icon without injecting markup', () => {
  act(() => root.render(<>{iconNames.map(name => <Icon key={name} name={name} className={`icon-${name}`} />)}</>));
  for (const name of iconNames) {
    const svg = host.querySelector(`svg.icon-${name}`);
    expect(svg, name).not.toBeNull();
    expect(svg.childElementCount, `${name} has no shapes`).toBeGreaterThan(0);
  }
});

it('draws both theme toggle icons and falls back for unknown names', () => {
  act(() => root.render(<><Icon name="sun" className="sun" /><Icon name="moon" className="moon" /><Icon name="not-an-icon" className="fallback" /></>));
  expect(host.querySelector('svg.sun circle')).not.toBeNull();
  expect(host.querySelector('svg.moon path')).not.toBeNull();
  expect(host.querySelector('svg.fallback').querySelectorAll('rect')).toHaveLength(4);
});
