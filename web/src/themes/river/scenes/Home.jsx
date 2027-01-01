import { useContext, useRef, useState } from 'react';
import { rupees } from '../../../data/calc.js';
import ShinyText from '../../../reactbits/ShinyText.jsx';
import { Stage } from '../../../ui/parts.jsx';
import { Amount } from '../../../ui/widgets.jsx';
import { useTheme } from '../../index.js';
import { Fish } from './drawings.jsx';
import RiverWater from './RiverWater.jsx';
import { Drizzle, HomeBanks, HomeBoat, HomeLife, SpendBoat } from './scenery.jsx';
import { HOME_FOAM, HOME_RIVERS } from './waterways.js';

const TRIBUTARY_TOPS = [196, 312, 420, 522];

export default function Home({ home, month, accounts, tiles, categories, latest, spent, onSpentShown }) {
  const { colours } = useTheme();
  const scroller = useRef(null);
  const [still] = useState(() => window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  // the more of this month's money is left, the higher the lake; it never drops below its label
  const lake = 666 - 72 * (home.income > 0 ? Math.max(0, Math.min(1, home.savings / home.income)) : 0);

  // On a tablet or computer the drawing fills the height and the lake runs the whole width;
  // the details sit beside the river if there is room, otherwise below it.
  const { wide, mainWidth, height } = useContext(Stage);
  const tall = wide ? Math.min(height / 772, 1.35) : 1;
  const beside = wide && mainWidth - 390 * tall >= 340;
  const zoom = !wide || beside ? tall : Math.min(1.15, mainWidth / 600);
  const sceneWidth = wide ? Math.ceil(mainWidth / zoom) : 390;
  const sceneHeight = beside ? Math.max(772, Math.ceil(height / zoom)) : 772;

  const scene = (
      <div className="scene" style={{ position: 'relative', width: sceneWidth, height: sceneHeight, zoom, overflow: 'hidden' }}>
        <HomeBanks />
        <RiverWater width={sceneWidth} height={sceneHeight} rivers={HOME_RIVERS} foam={HOME_FOAM} foamTop={62} foamBottom={702} lake={lake} />
        <HomeLife />
        <HomeBoat />
        <Fish style={{ left: wide ? sceneWidth * 0.66 : 268, top: lake + 44 }} />
        {/* spent past the budget: a drizzle on the river */}
        {home.remaining < 0 && !still && <Drizzle width={sceneWidth} height={sceneHeight} lake={lake} />}
        {spent && !still && <SpendBoat into={spent.into} label={`${spent.into ? '+' : ''}${rupees(spent.paise)}`} onDone={onSpentShown} />}

        <div style={{ position: 'absolute', left: 18, top: 20 }}>
          <h1 style={{ margin: 0, fontSize: 17, fontWeight: 700 }}>{month}, spent so far</h1>
          <div style={{ margin: '4px 0 8px', letterSpacing: -2 }}><Amount paise={home.spent} size={68} /></div>
          <div style={{ fontSize: 17, fontWeight: 700 }}>{home.remaining >= 0 ? `${rupees(home.remaining)} left of ${rupees(home.budget)}` : `${rupees(-home.remaining)} over ${rupees(home.budget)}`}</div>
          <div style={{ fontSize: 15, fontWeight: 600 }}>{home.daysToGo ? `${home.daysToGo} days to go` : 'Last day of the month'} · {home.percent}% used</div>
          <div style={{ fontSize: 15, fontWeight: 800 }}>{home.status}</div>
        </div>
        <div style={{ position: 'absolute', left: 275, top: 14, width: 86, textAlign: 'center', color: 'var(--on-water)' }}>
          <div style={{ fontSize: 14, fontWeight: 700 }}>Money in</div>
          <div style={{ fontSize: 20, fontWeight: 800, lineHeight: 1.1 }}>{rupees(home.income)}</div>
        </div>
        {accounts.map(([name, paise], i) => (
          <div key={name} style={{ position: 'absolute', left: 18, top: TRIBUTARY_TOPS[i] }}>
            <div style={{ fontSize: 15, fontWeight: 700, lineHeight: 1.2 }}>{name}</div>
            <div style={{ letterSpacing: -0.5 }}><Amount paise={paise} size={33} /></div>
          </div>
        ))}
        <div style={{ position: 'absolute', left: 18, top: 688, color: 'var(--on-water)' }}>
          <div style={{ fontSize: 16, fontWeight: 700 }}>{home.savings >= 0 ? 'Still in your lake (savings)' : 'Spent more than came in'}</div>
          <div style={{ letterSpacing: -1, fontSize: 46, fontWeight: 800, lineHeight: 1.15 }}><ShinyText text={rupees(Math.abs(home.savings))} color={colours.onWater} shineColor="#FFC933" speed={1.8} delay={2.5} shineWidth={30} /></div>
        </div>
        {!wide && <button type="button" className="pill" onClick={() => scroller.current.scrollTo({ top: 772, behavior: 'smooth' })} style={{ position: 'absolute', right: 14, top: 718, background: 'var(--paper)' }}>More ↓</button>}
      </div>
  );


  const details = <>{tiles}{categories}{wide && latest}</>;

  if (beside) {
    // the panel stays above the lake's highest level
    return (
      <div className="scroll">
        {scene}
        <div className="home-panel" style={{ position: 'absolute', left: 390 * zoom + 24, right: 24, top: 24, maxHeight: 560 * zoom - 24 }}>{details}</div>
      </div>
    );
  }
  return (
    <div className="scroll" ref={scroller}>
      {scene}
      {wide
        ? <div className="home-panel" style={{ padding: 20 }}>{details}</div>
        : <div style={{ background: 'var(--water)', padding: '16px 16px 22px', display: 'flex', flexDirection: 'column', gap: 12 }}>{details}</div>}
    </div>
  );
}
