# Chart paint

`chart-paint.pptx` derives from `chart-series-line.pptx`: the same three-slide
package with each chart part rewritten. Every part of the plot names a colour of
its own, so a colour tells which element drew a primitive.

| Slide | Chart | What it declares |
| --- | --- | --- |
| 1 | scatter, `lineMarker` | gridlines on both axes with their own `a:ln` (the x axis' at 25% alpha), axis lines and titles, a marker fill, a hollow marker, a `c:dPt` marker, one custom `c:dLbl`, one `c:smooth` series |
| 2 | line | `c:smooth val="1"` on one series and `0` on the other, gridlines at 15% alpha |
| 3 | horizontal bar | a `maxMin` category axis crossed at `autoZero` by the value axis |

On main `e135df21` slide 1 draws both markers and gridlines in the default
colours, no x gridline, x-axis line colour or x title, a value beside every point
of the two series without `c:dLbls`, and the custom label in the default style;
slides 1 and 2 join the smooth series with straight segments; slide 3 draws the
value axis under the bars instead of above the first category.
