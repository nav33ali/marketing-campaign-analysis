# Campaign Response and Purchase-Channel Analysis

**Type:** Portfolio project (marketing analytics / customer insight)
**Data:** Maven Analytics, Marketing Campaign Results (public domain). 2,240 customers, 28 fields.
**Tools:** Python (pandas), Excel (openpyxl workbook with a chart)
**Scope note:** Customer-level data with no campaign spend or cost. ROI and cost per acquisition are not calculated.

## Question
Which campaigns and customer groups accept offers, and where do customers buy?

## Approach
1. Checked data quality: 24 missing incomes, one implausible income (666,666) removed, no duplicate IDs.
2. Measured acceptance rate for each of the six campaigns (five earlier campaigns plus the last).
3. Compared store, web and catalogue purchase volumes.
4. Compared acceptance by total spend quartile and by discount use.
5. Reviewed country results, noting small samples.

## Findings
- **Campaign acceptance varied widely.** Campaign 2 was accepted by 1.3% of customers. Campaigns 3 to 5 were between 7.3% and 7.5%, and the last campaign reached 14.9%.
- **Store is the main purchase channel.** Store made up 46.2% of purchases, web 32.6% and catalogue 21.2%.
- **Discounts did not separate responders.** Last-campaign acceptance was 14.8% for below-median discount users and 15.1% for above-median users.
- **Spend is strongly linked to acceptance.** 53.9% of the highest-spend quartile accepted at least one campaign, against 10.2% of the lowest. This is an association: high spenders may also get more offers.
- **Wine dominates spend.** Wine is 50.2% of total spend, meat 27.6%.

## Recommendations
1. Retire or rework Campaign 2 type offers, given the 1.3% acceptance rate.
2. Prioritise high-spend customers for offers, but test whether offers change behaviour, using a control group.
3. Do not rely on discounts alone to select responders, since discount use did not predict acceptance here.
4. Collect campaign cost data before making any budget or ROI decision.

## Limitations
- No campaign cost, so ROI and cost per acquisition cannot be calculated.
- Purchase channel counts show where customers buy, not what each channel earns.
- Spend and offer exposure overlap, so the spend link is not proof of cause.
- Country samples are small (Mexico has 3 customers), so country rates are indicative only.

## Files
- `build_campaign_analysis.py`: reproduces every figure in this README and the workbook.
- `Campaign_Response_Analysis.xlsx`: Summary, Campaigns (with chart), Channels, Spend quartiles, Discount use, Countries, Spend by category, Data quality.
- `Marketing_Data.csv`: source data from Maven Analytics (public domain).
