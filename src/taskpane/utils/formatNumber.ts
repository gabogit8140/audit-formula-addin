/**
 * Formats a number value using # ##0.00 format (space as thousand separator).
 * Non-numeric values are returned as strings unchanged.
 */
export const formatNumber = (val: any): string => {
  if (typeof val === "number") {
    const parts = val.toFixed(2).split(".");
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, " ");
    return parts.join(".");
  }
  return String(val);
};
