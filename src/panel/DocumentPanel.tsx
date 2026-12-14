import { EdgeEditor } from "./EdgeEditor";
import { PAGE_SIZES, type PageSetup, type PageSizeName } from "../editor/pageSetup";

const PX_PER_CM = 96 / 2.54;
const MARGINS = ["marginTop", "marginBottom", "marginLeft", "marginRight"] as const;

interface Props {
  pageSetup: PageSetup;
  onPageSetup: (setup: PageSetup) => void;
}

const cm = (px: number) => ((px / 96) * 2.54).toFixed(1);

export function DocumentPanel({ pageSetup, onPageSetup }: Props) {
  const set = (patch: Partial<PageSetup>) => onPageSetup({ ...pageSetup, ...patch });

  return (
    <>
      <h3>Page</h3>
      <label className="field">
        <span>Size</span>
        <select value={pageSetup.custom ? "" : pageSetup.size} onChange={(event) => set({ size: event.target.value as PageSizeName, custom: undefined })}>
          {pageSetup.custom && <option value="">From the file ({cm(pageSetup.custom.width)} × {cm(pageSetup.custom.height)} cm)</option>}
          {Object.keys(PAGE_SIZES).map((size) => (
            <option key={size}>{size}</option>
          ))}
        </select>
      </label>
      <label className="field">
        <span>Orientation</span>
        <select value={pageSetup.landscape ? "landscape" : "portrait"} onChange={(event) => set({ landscape: event.target.value === "landscape" })}>
          <option value="portrait">Portrait</option>
          <option value="landscape">Landscape</option>
        </select>
      </label>
      <div className="field-grid">
        {MARGINS.map((margin) => (
          <label className="field" key={margin}>
            <span>{margin.replace("margin", "")} margin (cm)</span>
            <input
              type="number"
              min={0.5}
              max={8}
              step={0.1}
              value={+(pageSetup[margin] / PX_PER_CM).toFixed(2)}
              onChange={(event) => {
                const cm = Number(event.target.value);
                // Margins outside this range leave no room for the text or the header.
                if (cm >= 0.5 && cm <= 8) set({ [margin]: Math.round(cm * PX_PER_CM) });
              }}
            />
          </label>
        ))}
      </div>

      <h3>Headers &amp; footers</h3>
      <EdgeEditor header={pageSetup.header} footer={pageSetup.footer} onChange={set} />
    </>
  );
}
