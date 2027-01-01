// The React Bits components the app uses, in the colours of the chosen theme.
import React from 'react';
import SloshGauge from '../reactbits/SloshGauge.jsx';
import Counter from '../reactbits/Counter.jsx';
import ActivityRibbon from '../reactbits/ActivityRibbon.jsx';
import HoldButton from '../reactbits/HoldButton.jsx';
import SwipeRow from '../reactbits/SwipeRow.jsx';
import SwipeToast from '../reactbits/SwipeToast.jsx';
import RubberSegment from '../reactbits/RubberSegment.jsx';
import JellyRadio from '../reactbits/JellyRadio.jsx';
import { useTheme } from '../themes/index.js';
import './widgets.css';

const Icon = ({ d }) => (
  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d={d} /></svg>
);
const BIN = <Icon d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5" />;
const PEN = <Icon d="M4 20l1-5L16 4l4 4L9 19z" />;

// one History entry: swipe left, or tap the dots
const EntryRow = ({ rowId, name, open, onOpenChange, onEdit, onDelete, children }) => {
  const { colours } = useTheme();
  return (
  <SwipeRow key={rowId} height={56} radius={14} actionWidth={72} commitAt={0.75} rowColor={colours.row} textColor={colours.ink} drawerColor={colours.rowEdit} actionColor={colours.danger}
    label={name} open={open} onOpenChange={onOpenChange} onCommit={onDelete}
    actions={[{ id: 'delete', label: 'Delete', icon: BIN }, { id: 'edit', label: 'Edit', icon: PEN, color: colours.rowEdit, onSelect: onEdit }]}>
    <div className="entry-row__body">{children}</div>
    <button type="button" className="entry-row__dots" aria-label={open ? 'Close' : 'Edit or delete ' + name} data-row-toggle="" onClick={(e) => e.detail === 0 && onOpenChange(!open)}>⋮</button>
  </SwipeRow>
  );
};
const Toast = ({ toast, onClose }) => {
  const { colours } = useTheme();
  return toast ? (
  <SwipeToast key={toast.id} inline title={toast.title} description={toast.desc} actionLabel={toast.undo ? 'Undo' : ''} onAction={toast.undo} onClose={() => onClose(toast.id)}
    duration={toast.undo ? 5000 : 2600} background={colours.toast} color={colours.onToast} fuseColor={colours.toastLine} width={358} radius={18} />
) : null;
};
const Segment = (p) => {
  const { colours } = useTheme();
  return <RubberSegment size="lg" radius={16} trackColor={colours.card} thumbColor={colours.chosen} textColor={colours.ink} activeTextColor={colours.onChosen} {...p} aria-label={p.label} />;
};
const Chips = ({ label, ...p }) => {
  const { colours } = useTheme();
  // keep the chosen chip in view
  const box = React.useRef(null);
  React.useEffect(() => {
    const on = box.current?.querySelector('[data-on="true"]');
    let scroller = box.current?.parentElement;
    while (scroller && getComputedStyle(scroller).overflowX !== 'auto') scroller = scroller.parentElement;
    if (on && scroller && scroller.scrollWidth > scroller.clientWidth) scroller.scrollTo({ left: on.offsetLeft + on.offsetWidth / 2 - scroller.clientWidth / 2, behavior: 'smooth' });
  }, [p.value]);
  return <div ref={box} style={{ position: 'relative', width: 'max-content', minWidth: '100%' }}>
    <JellyRadio size="lg" radius={22} gap={7} swell={0.1} barge={3} shrink={0.03} chipColor="transparent" activeColor={colours.chosen} textColor={colours.ink} activeTextColor={colours.onChosen} ariaLabel={label} {...p} />
  </div>;
};
const Hold = (p) => {
  const { colours } = useTheme();
  return <HoldButton size="lg" radius={16} holdTime={1200} waveAmplitude={9} glow={false} resetAfter={600} backgroundColor={colours.card} textColor={colours.dangerText} fillColor={colours.danger} doneLabel="Deleted" icon={BIN} {...p}>Hold to delete</HoldButton>;
};
const Trend = (p) => {
  const { colours, words } = useTheme();
  return <ActivityRibbon label={words.trend} color={colours.chart} width="100%" height={118} strokeWidth={4} {...p} />;
};
// a whole rupee amount whose digits roll
const Amount = ({ paise, size, color, ...p }) => {
  const { colours } = useTheme();
  return <Counter value={Math.round(Math.abs(paise) / 100)} locale="en-IN" prefix={paise < 0 ? '−₹' : '₹'} fontSize={size} fontWeight={800} textColor={color || colours.ink} motionBlur={false} {...p} />;
};

export { SloshGauge, Amount, EntryRow, Toast, Segment, Chips, Hold, Trend };
