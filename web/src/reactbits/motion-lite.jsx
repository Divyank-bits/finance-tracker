// Only the parts of Motion these components use, so the app stays small.
import React, { forwardRef, useLayoutEffect, useRef } from 'react';
import { useMotionValue, useReducedMotion, useTransform } from 'motion/react';
import { animateMotionValue, isMotionValue, motionValue } from 'motion-dom';

const animate = (value, to, options) => {
  value.start(animateMotionValue('', value, to, options));
  return value.animation ?? { then: (fn) => Promise.resolve().then(fn) };
};
const plain = (style = {}) => Object.fromEntries(Object.entries(style).map(([k, v]) => [k, isMotionValue(v) ? v.get() : v]));
const make = (Tag) =>
  forwardRef(function MotionLite({ style, ...rest }, ref) {
    const el = useRef(null);
    const live = Object.entries(style ?? {}).filter(([, v]) => isMotionValue(v));
    useLayoutEffect(() => {
      const stops = live.map(([k, v]) => {
        const put = (x) => { if (el.current) el.current.style[k] = x; };
        put(v.get());
        return v.on('change', put);
      });
      return () => stops.forEach((stop) => stop());
    }, live.map(([, v]) => v));
    return <Tag {...rest} style={plain(style)} ref={(n) => { el.current = n; if (typeof ref === 'function') ref(n); else if (ref) ref.current = n; }} />;
  });
const motion = { div: make('div'), button: make('button') };

export { animate, motion, motionValue, useMotionValue, useReducedMotion, useTransform };
