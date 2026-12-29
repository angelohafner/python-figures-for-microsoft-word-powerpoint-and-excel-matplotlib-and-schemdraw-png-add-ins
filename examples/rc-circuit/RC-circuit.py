import schemdraw
import schemdraw.elements as elm

with schemdraw.Drawing(show=False) as d:
    d.config(unit=3.5, fontsize=15, lw=2)
    d += elm.SourceV().up().label("5 V")
    d += elm.Resistor().right().label(r"$1\,\mathrm{k}\Omega$")
    d += elm.Dot()
    d += elm.Line().right().length(1.5)
    d += elm.Dot(open=True).label(r"$V_{out}$", loc="right")
    d.move(-1.5, 0)
    d += elm.Capacitor().down().label(r"$100\,\mu F$")
    d += elm.Ground()
    d += elm.Line().left()

d.save(OUTPUT, dpi=DPI, transparent=TRANSPARENT)
