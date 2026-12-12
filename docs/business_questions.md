# Business Questions Answered

This project answers **15 core commercial & operational questions** using Excel formulas (`SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `IFERROR`, `XLOOKUP`), Power Query cleaning, PivotTables with slicers, and visual dashboards on the **Sample Superstore** dataset (2014–2017).

---

## 📈 Revenue, Growth & Seasonality
1. **What are total 4-year sales, net profit, overall profit margin, and total order volume?**
   - **Answer:** `$2,297,200.86` in total sales, `$286,397.02` in net profit (`12.47%` margin), across `5,009` unique orders (`9,994` line items) and `37,873` units sold. Average Order Value (AOV) is `$458.61`.
2. **How did sales and profit trend year-over-year (2014–2017)?**
   - **Answer:** After a slight `-2.83%` sales dip in 2015 (`$470.5K`, though profit rose `+24.37%` to `$61.6K`), revenue accelerated `+29.47%` in 2016 (`$609.2K`) and `+20.36%` in 2017 (`$733.2K`).
3. **Which quarters and months drive peak seasonal demand?**
   - **Answer:** **Q4 accounts for `38.22%` of total revenue** (`$878,078`), led by **November (`$352,461`)** and **December (`$325,294`)**—over 5× higher than February (`$59,751`).

---

## 📦 Category & Sub-Category Profitability
4. **Which product category contributes the most revenue vs. the most profit?**
   - **Answer:** **Technology** leads both revenue (`$836,154`, `36.4%` share) and profit (`$145,455`, `17.40%` margin). **Office Supplies** achieves a nearly identical `17.04%` margin (`$122,491` profit).
5. **Why is Furniture underperforming despite high sales volume?**
   - **Answer:** **Furniture** generates `$742,000` (`32.3%` of revenue) yet yields only `$18,451` profit (`2.49%` margin). Heavy discounting on **Tables** (`26.1%` avg discount → `-$17,725` loss) and **Bookcases** (`21.1%` avg discount → `-$3,473` loss) wipes out profit from Chairs and Furnishings.
6. **Which sub-categories are the highest-margin winners vs. worst loss-makers?**
   - **Answer:** Top profit generators: **Copiers** (`$55,618`, `37.2%` margin), **Phones** (`$44,516`, `13.5%`), **Accessories** (`$41,937`, `25.1%`), and **Paper** (`$34,054`, `43.4%`). Loss-makers: **Tables** (`-$17,725`), **Bookcases** (`-$3,473`), and **Supplies** (`-$1,189`).
7. **Which individual SKUs generated the largest profits and largest losses?**
   - **Answer:** Top SKU: *Canon imageCLASS 2200 Advanced Copier* (`+$25,199.93` profit on `$61,599.82` sales). Worst SKU: *Cubify CubeX 3D Printer Double Head Print* (`-$8,879.97` loss on `$11,099.96` sales).

---

## 🏷️ Discounting & Loss-Order Analysis
8. **How severely do discounts erode profitability?**
   - **Answer:** At **0% discount** (`4,798` rows), Superstore earns `$320,988` profit (`29.51%` margin, **0 loss rows**). At **26–45% discount**, margin flips to **`-15.99%`** (`-$38,311` loss, `90.4%` loss rate). At **46%+ discount**, **100% of all 922 line items lose money** (`-$97,065` loss, `-78.82%` margin).
9. **What percentage of all order line items are unprofitable, and how much profit do they destroy?**
   - **Answer:** **`1,871` of `9,994` line items (`18.72%`)** generated negative profit, destroying **`-$156,131.29`** in cumulative margin.

---

## 🗺️ Regional & State Performance
10. **How do the four US regions compare on revenue and margin?**
    - **Answer:** **West** leads (`$725.5K` sales, `$108.4K` profit, `14.94%` margin), followed by **East** (`$678.8K`, `$91.5K`, `13.48%`) and **South** (`$391.7K`, `$46.7K`, `11.93%`). **Central** trails badly at **`7.92%` margin** (`$501.2K` sales, `$39.7K` profit).
11. **Which states drive the most profit, and which states are bleeding cash?**
    - **Answer:** Top 3 states: **California** (`$76,381`), **New York** (`$74,039`), **Washington** (`$33,403`). Bottom 5 loss states: **Texas** (`-$25,729`, `37.0%` avg discount), **Ohio** (`-$16,971`, `32.5%` avg discount), **Pennsylvania** (`-$15,560`), **Illinois** (`-$12,608`, `39.0%` avg discount), and **North Carolina** (`-$7,491`).

---

## 👥 Customer Segments & Fulfillment Operations
12. **Which customer segment delivers the largest share vs. highest margin?**
    - **Answer:** **Consumer** drives `50.6%` of sales (`$1,161,401`, `11.55%` margin), **Corporate** drives `30.7%` (`$706,146`, `13.03%` margin), and **Home Office** has the highest margin (`14.03%` on `$429,653` sales).
13. **Are our highest-revenue customers actually our most profitable?**
    - **Answer:** No! **Sean Miller** (`SM-20320`), the #1 customer by gross sales (`$25,043.05`), produced **`-$1,980.74` net loss**, whereas #2 **Tamara Chand** (`$19,052.22` sales) delivered **`+$8,981.32` profit (`47.1%` margin)**.
14. **Which shipping mode is most used, and what is the average delivery lead time?**
    - **Answer:** **Standard Class** handles `59.8%` of all orders (`2,994` of `5,009` orders, `5.01` avg ship days), while overall fulfillment averages **`3.96` days** (`0.04` days for Same Day, `2.18` for First Class, `3.24` for Second Class).
15. **What immediate pricing policy change would recover the most profit?**
    - **Answer:** Capping discounts at **20%** (and requiring manager approval above 20%)—especially in Texas, Illinois, Ohio, Pennsylvania, and on Furniture Tables/Bookcases—targets the `-$135,376` net loss currently concentrated in the `26%+` discount tiers.
