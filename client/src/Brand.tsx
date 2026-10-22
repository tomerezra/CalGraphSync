import icon from './assets/logo-icon.png';
import { DISPLAY_VERSION } from './version';

/** The product's name, in the colours of its logo. */
export const PRODUCT = 'CalGraphSync';

/** The logo's mark and the product's name with its version, for the foot of the page and the guide; large at the head of the guide. */
export function Brand({ large = false }: { large?: boolean }) {
  return (
    <span className={large ? 'brand brand-large' : 'brand'} dir="ltr">
      <img src={icon} alt="" />
      <span className="brand-name">Cal<b>Graph</b>Sync</span>
      <span className="brand-version">v{DISPLAY_VERSION}</span>
    </span>
  );
}
