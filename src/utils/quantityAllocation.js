import { toFiniteNumber } from "./text";

/**
 * Split one G.W. or one pallet over its own source rows, in source order.
 * A single row owns the full amount, including a standalone Additional Pallet.
 * In a shared group, an unknown QTY makes every fraction indeterminate.
 */
export function allocateByQuantity(items, total, decimalPlaces) {
  if (items.length === 1) return [total];

  const quantities = items.map((item) => toFiniteNumber(item.quantity));
  if (quantities.some((qty) => qty === null || qty < 0)) return null;

  const totalQty = quantities.reduce((sum, qty) => sum + qty, 0);
  if (!Number.isFinite(totalQty) || totalQty <= 0) return null;

  // Calculate weight directly from QTY. A rounded pallet share can lose weight.
  if (decimalPlaces === undefined) {
    return quantities.map((qty) => (total * qty) / totalQty);
  }

  // Assign the remaining units to the largest remainders, breaking ties in
  // source order. For example, three equal shares must add up to 1.000.
  const scale = 10 ** decimalPlaces;
  const totalUnits = Math.round(total * scale);
  const exactUnits = quantities.map((qty) => (totalUnits * qty) / totalQty);
  const units = exactUnits.map(Math.floor);
  const remaining = totalUnits - units.reduce((sum, value) => sum + value, 0);

  if (remaining > 0) {
    const ranked = exactUnits.map((value, index) => ({
      index,
      remainder: value - units[index],
    }));
    ranked.sort((a, b) => b.remainder - a.remainder || a.index - b.index);
    for (let i = 0; i < remaining; i += 1) {
      units[ranked[i].index] += 1;
    }
  }

  return units.map((value) => value / scale);
}
