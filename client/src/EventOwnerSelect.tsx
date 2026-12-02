// The event form's owner: "שכבה או מסגרת" - a unit, or (written "layer:<id>") a layer; layers first.
import type { EventFields, Layer, Unit } from './types';

export function OwnerSelect({ form, layerOptions, unitOptions, setOwner }: {
  form: Pick<EventFields, 'unitId' | 'layerId'>;
  layerOptions: Layer[];
  unitOptions: { unit: Unit; depth: number }[];
  setOwner: (value: string) => void;
}) {
  return (
    <label>
      {layerOptions.length ? 'שכבה או מסגרת' : 'מסגרת'}
      <select
        value={form.layerId ? `layer:${form.layerId}` : form.unitId}
        onChange={(e) => setOwner(e.target.value)}
        required
      >
        {/* Its unit or layer was deleted: an existing one must be chosen. */}
        {!form.unitId && !form.layerId && (
          <option value="" disabled>
            {layerOptions.length ? 'יש לבחור שכבה או מסגרת' : 'יש לבחור מסגרת'}
          </option>
        )}
        {layerOptions.length > 0 && (
          <optgroup label="שכבות">
            {layerOptions.map((option) => (
              <option key={option.id} value={`layer:${option.id}`}>
                {option.name}
              </option>
            ))}
          </optgroup>
        )}
        {/* With layers to choose from too, each list under its own heading, layers first. */}
        {layerOptions.length > 0 && unitOptions.length > 0 ? (
          <optgroup label="מסגרות">
            {unitOptions.map(({ unit, depth }) => (
              <option key={unit.id} value={unit.id}>
                {'   '.repeat(depth) + unit.name}
              </option>
            ))}
          </optgroup>
        ) : (
          unitOptions.map(({ unit, depth }) => (
            <option key={unit.id} value={unit.id}>
              {'   '.repeat(depth) + unit.name}
            </option>
          ))
        )}
      </select>
    </label>
  );
}
