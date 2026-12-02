# Meesho Price Tracker — Setup (laptop band ho tab bhi chalta hai)

GitHub Actions har din 11:00 AM IST par apne-aap script chalayega aur
`data/price_<handle>.xlsx` repo me update karke commit kar dega.
Aapko laptop/desktop open rakhne ki zarurat nahi.

## Ek-baar setup
1. GitHub par ek PRIVATE repo banao, jaise `meesho-price-tracker`.
2. Ye 3 cheezein repo me daalo (same folder structure):
   - meesho_price_tracker.py
   - requirements.txt
   - .github/workflows/price-tracker.yml
3. Commit + push. Bas.

## Track kaun-kaun se store?
`meesho_price_tracker.py` ke upar `STORES` list me handle add karo.
handle = store link ka `meesho.com/<handle>` wala part.
Abhi set hai: AMOURHYGIENEPRIVATELIMITED + AmourGurgaon (dono apne).
Competitor baad me isi list me add kar denge.

## Chalana / test
- Auto: roz 11 AM IST (cron: `30 5 * * *` UTC).
- Manual: GitHub repo → Actions tab → "Meesho Price Tracker" → Run workflow.
- Pehli run ke baad `data/price_AMOURHYGIENEPRIVATELIMITED.xlsx` repo me dikhega.
  Us file ko kabhi bhi download kar sakte ho (laptop, phone, kahin se).

## Variant-level tracking (ZAROORI)
Meesho store par har card ek CATALOG hai, aur ek catalog ke andar kai alag listings
ho sakti hain (store par "+8 More" / "+3 More"). Har listing ka apna PID aur apni
price hoti hai. Script `ENUMERATE_VARIANTS = True` ke saath har catalog ke SAARE
member listings nikaalta hai (sirf dikhne wala ek nahi). Isliye total SKU count
store ke "54 products" se kaafi zyada ho sakta hai (har catalog ×  uske listings).
Pehli run par `[debug] members in first catalog: N` line dekhna — agar N=1 aaye
aur aapko pata ho catalog me zyada hain, wo line mujhe bhej dena.

## Output format (har store ki alag Excel)
Fixed columns: PID | Catalog ID | Catalog Name | Category | MRP | Disc% | Rating |
Ratings/Reviews | Product Link
Uske baad har run ka column: `Sell <YYYY-MM-DD>`
Day-2 se auto: `Δ (last-prev)` (aaj - kal) aur `Δ%`.
PID row ki permanent key hai (slug se derive hoti hai, Meesho ke numeric PID se match).

## Pehli run ka console
Pehli baar `[debug] feed product fields: [...]` print hoga — agar kabhi columns
blank aayein to wo line share kar dena, field-mapping 2 min me fix ho jayegi.

## Agar GitHub runner ko Meesho block kare (Akamai)
Backup plan: Claude ka daily scheduled task (Claude ka apna fetch Meesho tak
pahunchta hai — test ho chuka) jo prices laa ke isi repo me commit kare.
Bologe to wo set kar dunga.
