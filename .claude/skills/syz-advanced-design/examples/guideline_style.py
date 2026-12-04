"""Guideline-style demo deck: section dividers, orange titles, one glow box per slide,
figures on white. Every figure here is ILLUSTRATIVE and labelled so on the slides.

    python .claude/skills/syz-advanced-design/examples/guideline_style.py output/guideline_demo.pptx
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from syz_advanced import AdvancedDeck, T   # noqa: E402

out = Path(sys.argv[1] if len(sys.argv) > 1 else "output/guideline_demo.pptx")
d = AdvancedDeck(name="Guideline demo")
L, W = d.LEFT, d.WIDTH
d.cover("A structured product in five slides", kicker="EDUCATION",
        subtitle="Illustrative example of the Syz guideline style", dateline="Illustrative")

d.section(1, "How it works")
sec = "Section 1  |  How it works"
s = d.page("Three steps, one known outcome", "A capital-protected note, simplified", sec)
y = d.top_in(s) + 0.1
d.flow(s, [("savings", "You invest", "100% of the amount on day one."),
           ("calendar_month", "Coupons are paid", "Every quarter, if the condition is met."),
           ("flag", "At maturity", "Capital back, subject to the protection level.")], y=y, body_h=0.6)
d.glow_box(s, L, y + 2.55, W, 1.75)
d.stats(s, [(None, "6.0%", "Coupon p.a. (illustrative)", T.TIGER_ORANGE),
            (None, "60%", "Protection level", T.SPACE_BLUE),
            (None, "2 years", "Tenor", T.SPACE_BLUE)], y=y + 2.7, x=L + 0.2, w=W - 0.4, h=1.45, fig_size=30)
d.footnote(s, "All figures illustrative.")

s = d.page("Where the money goes", "Illustrative allocation", sec)
y = d.top_in(s)
d.donut(s, [("Bonds", 0.5, "High-grade, short", T.TIGER_ORANGE),
            ("Equities", 0.3, "Quality, global", T.SPACE_BLUE),
            ("Gold", 0.1, "Diversifier", T.GOLD_YELLOW),
            ("Cash", 0.1, "Liquidity", T.BLUEBERRY_BLUE)], L, y, W, 3.9, centre="Portfolio")
d.message(s, "One message per slide, in one line.", y=y + 4.3)

d.section(2, "Next steps")
s = d.page("How we put it in place", "Illustrative timeline", "Section 2  |  Next steps")
y = d.top_in(s)
d.timeline_h(s, [("Week 1", "Agree the objective"), ("Week 2", "Choose the terms"),
                 ("Week 3", "Trade"), ("Quarterly", "Review")], y=y + 0.85)
d.disclaimer()
d.closing()
out.parent.mkdir(parents=True, exist_ok=True)
d.save(out)
print(out)
