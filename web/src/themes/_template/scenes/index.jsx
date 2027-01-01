// What this theme draws itself. Names: ../../names.js. Anything not exported here is drawn by River.
import './scenes.css';

/** One easy part to start with: the month's investments as a plain bar. share is 0 to 1. */
export const Plant = ({ share }) => <div className="month-bar" aria-hidden="true"><i style={{ height: `${Math.max(3, share * 100)}%` }} /></div>;
