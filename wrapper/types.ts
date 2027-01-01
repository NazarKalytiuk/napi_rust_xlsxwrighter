// Option types that several modules share.

/** A color stored as an RGB value: a named color or a `#RRGGBB` hex code */
export type RgbColor =
  | 'black'
  | 'blue'
  | 'brown'
  | 'cyan'
  | 'gray'
  | 'green'
  | 'lime'
  | 'magenta'
  | 'navy'
  | 'orange'
  | 'pink'
  | 'purple'
  | 'red'
  | 'silver'
  | 'white'
  | 'yellow'
  | `#${string}`;

// Hex colors like #FF0000

/**
 * A color on the workbook theme's palette, as shown in Excel's color picker:
 * `theme:<color>:<shade>` with a column `color` from 0 to 9 and a `shade` row
 * from 0 (the theme color itself) to 5. For example, `'theme:4:0'` is
 * "Blue, Accent 1" in the default Office theme and `'theme:4:2'` is
 * "Blue, Accent 1, Lighter 60%".
 */
export type ThemeColor = `theme:${number}:${number}`;

/**
 * Color value - a named color, a `#RRGGBB` hex code, or a theme color.
 * Theme colors are accepted by cell formats (font, fill and border colors),
 * worksheet tab colors, shapes, charts and sparklines.
 */
export type Color = RgbColor | ThemeColor;

/**
 * A date and optional time of day, taken as it is, without a time zone:
 * - a `Date` is its UTC date and time
 * - a `number` is a Unix timestamp in seconds
 * - a `string` is an ISO 8601 date with an optional time, such as `'2026-01-25'` or
 *   `'2026-01-25T12:30:00'`
 * - an object has the parts; January is month 1
 */
export type DatetimeValue =
  | Date
  | number
  | string
  | { year: number; month: number; day: number; hour?: number; min?: number; sec?: number };

/**
 * How an image, chart, shape, button or note changes with the cells under it: it moves and sizes
 * with them, only moves, or does neither. `moveAndSizeAfter` is like `moveAndSize`, but an
 * object on hidden rows or columns gets its size only when they are shown.
 */
export type ObjectMovement = 'moveAndSize' | 'moveOnly' | 'none' | 'moveAndSizeAfter';

/**
 * How a chart or sparkline shows empty cells: as gaps, as zeros, or with a line that connects
 * the points next to them.
 */
export type EmptyCells = 'gaps' | 'zero' | 'connected';
