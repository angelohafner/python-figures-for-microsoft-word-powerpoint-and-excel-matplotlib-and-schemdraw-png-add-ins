import schemdraw
import schemdraw.elements as elm

# Unloaded voltage divider
v, r1, r2 = 12, 2200, 1000
out = v * r2 / (r1 + r2)
with schemdraw.Drawing(show=False) as d:
    d += elm.SourceV().up().label(f"{v} V")
    d += elm.Resistor().right().label(f"{r1} Ω")
    node = d.here
    d += elm.Dot()
    d += elm.Resistor().down().label(f"{r2} Ω")
    d += elm.Ground()
    d += elm.Line().left()
    d += elm.Line().at(node).right().length(1.8)
    d += elm.Dot(open=True).label(f"{out:.2f} V", loc="right")
d.save(OUTPUT, dpi=DPI, transparent=TRANSPARENT)
