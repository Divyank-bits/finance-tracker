// River styling of the React Bits components (from the design preview).
import React from 'react';
import SloshGauge from '../reactbits/SloshGauge.jsx';
import Counter from '../reactbits/Counter.jsx';
import ActivityRibbon from '../reactbits/ActivityRibbon.jsx';
import HoldButton from '../reactbits/HoldButton.jsx';
import SwipeRow from '../reactbits/SwipeRow.jsx';
import SwipeToast from '../reactbits/SwipeToast.jsx';
import RubberSegment from '../reactbits/RubberSegment.jsx';
import JellyRadio from '../reactbits/JellyRadio.jsx';
import '../reactbits/river.css';

const INK = '#17205C', WATER = '#1A4FC4', LAND = '#F4B942', SAND = '#FFE7A6';
const Icon = ({ d }) => (
  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d={d} /></svg>
);
const BIN = <Icon d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5" />;
const PEN = <Icon d="M4 20l1-5L16 4l4 4L9 19z" />;

// one History entry: swipe left, or tap the dots
const RiverRow = ({ rowId, name, open, onOpenChange, onEdit, onDelete, children }) => (
  <SwipeRow key={rowId} height={56} radius={14} actionWidth={72} commitAt={0.75} rowColor={LAND} textColor={INK} drawerColor={WATER} actionColor="#B3261E"
    label={name} open={open} onOpenChange={onOpenChange} onCommit={onDelete}
    actions={[{ id: 'delete', label: 'Delete', icon: BIN }, { id: 'edit', label: 'Edit', icon: PEN, color: WATER, onSelect: onEdit }]}>
    <div className="river-row__body">{children}</div>
    <button type="button" className="river-row__dots" aria-label={open ? 'Close' : 'Edit or delete ' + name} data-row-toggle="" onClick={(e) => e.detail === 0 && onOpenChange(!open)}>⋮</button>
  </SwipeRow>
);
const RiverToast = ({ toast, onClose }) => toast ? (
  <SwipeToast key={toast.id} inline title={toast.title} description={toast.desc} actionLabel={toast.undo ? 'Undo' : ''} onAction={toast.undo} onClose={() => onClose(toast.id)}
    duration={toast.undo ? 5000 : 2600} background={INK} color="#ffffff" fuseColor="#7FB2FF" width={358} radius={18} />
) : null;
const RiverSegment = (p) => <RubberSegment size="lg" radius={16} trackColor={SAND} thumbColor={INK} textColor={INK} activeTextColor="#ffffff" {...p} aria-label={p.label} />;
const RiverChips = ({ label, ...p }) => {
  // keep the chosen chip in view
  const box = React.useRef(null);
  React.useEffect(() => {
    const on = box.current?.querySelector('[data-on="true"]');
    let scroller = box.current?.parentElement;
    while (scroller && getComputedStyle(scroller).overflowX !== 'auto') scroller = scroller.parentElement;
    if (on && scroller && scroller.scrollWidth > scroller.clientWidth) scroller.scrollTo({ left: on.offsetLeft + on.offsetWidth / 2 - scroller.clientWidth / 2, behavior: 'smooth' });
  }, [p.value]);
  return <div ref={box} style={{ position: 'relative', width: 'max-content', minWidth: '100%' }}>
    <JellyRadio size="lg" radius={22} gap={7} swell={0.1} barge={3} shrink={0.03} chipColor="transparent" activeColor={INK} textColor={INK} activeTextColor="#ffffff" ariaLabel={label} {...p} />
  </div>;
};
const RiverHold = (p) => <HoldButton size="lg" radius={16} holdTime={1200} waveAmplitude={9} glow={false} resetAfter={600} backgroundColor={SAND} textColor="#8E1B14" fillColor="#B3261E" doneLabel="Deleted" icon={BIN} {...p}>Hold to delete</HoldButton>;
const RiverTrend = (p) => <ActivityRibbon label="Monthly trend" color={WATER} width="100%" height={118} strokeWidth={4} {...p} />;

export { SloshGauge, Counter, RiverRow, RiverToast, RiverSegment, RiverChips, RiverHold, RiverTrend };
