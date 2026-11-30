"""Worked example: builds a 4-slide sample deck from brand.json so a group can see the template before real content goes in.
Run:  python3 build_example.py [brand.json] [out.pptx]
Then: ../scripts/render.sh out.pptx   (real PowerPoint render to PDF + PNGs)"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))
import deck_kit as K

brand = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "brand.json")
out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.getcwd(), "Template-Sample.pptx")
K.load_brand(brand)
prs = K.new_deck()
P = K.PAL

# 1. Argument slide: SAS + three evidence panels
s = K.content_slide(prs, "Capture demand at the moment the customer is already buying", 4, section=1,
                    notes="Sources: [1] survey; [2] industry report. Replace with real sources.")
for i, (head, body) in enumerate([("Demand", "**XX% of surveyed customers would buy** when the offer is shown at the point of sale.^1^"),
                                  ("Precedent", "**The model is proven elsewhere:** name a company or industry that already does this.^2^"),
                                  ("Value", "**The partner gains customers** it would not reach on its own; state how many times its cost it gets back.")]):
    x = K.M + i * 4.15
    K.block(s, x, K.TOP + 0.1, 3.95, 3.6, [f"[24]##{head}##", body])

# 2. Numbers slide: big numbers + one explanation line
s = K.content_slide(prs, "Generate $XXM in value over five years in the base case", 5, section=3)
for i, (num, cap) in enumerate([("$XXM", "Five-year NPV at the WACC"), ("XX%", "Customers who buy (base case)"), ("$XX", "Profit per unit")]):
    K.big_num(s, K.M + i * 4.15, K.TOP + 0.3, 3.9, num, cap)
K.block(s, K.M, 4.6, K.W - 2 * K.M, 1.6, ["**How the numbers connect:** units × take rate × average ticket × margin, minus operating and setup costs, discounted at the WACC. Explain the logic, not only the result."], fill=P["SOFT"])

# 3. Appendix slide (same font floors apply)
s = K.content_slide(prs, "Appendix: survey method and sample", 20, section=4)
K.block(s, K.M, K.TOP + 0.1, K.W - 2 * K.M, 2.4, ["**Method.** Who was surveyed, how many, when, and how stated intent was converted into the take rate.^3^"])

# 4. Works Cited at the very end, endnotes grouped by slide
K.works_cited(prs, ["Slide 4", "1  Team survey, November 2026.", "2  Industry report (replace with the real source).",
                    "Slide 20", "3  Team survey, November 2026 (method and sample)."], n=21)

prs.save(out); print("saved", out)
K.check(prs)
