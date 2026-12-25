"""Campaign response and purchase-channel analysis.
Source: Maven Analytics, Marketing Campaign Results (public domain), 2,240 customers.
The file has no campaign spend or cost, so ROI and cost per acquisition are NOT calculated."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

df = pd.read_csv('Marketing_Data.csv', encoding='utf-8-sig')
df.columns = [c.strip() for c in df.columns]
raw_rows = len(df)
income_missing = int(df['Income'].isna().sum())
income_max = df['Income'].max()
df['Income_clean'] = df['Income'].where(df['Income'] < 200000)   # drop one implausible outlier (666,666)
mnt = [c for c in df.columns if c.startswith('Mnt')]
df['TotalSpend'] = df[mnt].sum(axis=1)
df['AnyCampaign'] = df[['AcceptedCmp1','AcceptedCmp2','AcceptedCmp3','AcceptedCmp4','AcceptedCmp5','Response']].max(axis=1)
df['SpendQuartile'] = pd.qcut(df['TotalSpend'], 4, labels=['Q1 lowest','Q2','Q3','Q4 highest']).astype(str)
df['HadDeals'] = df['NumDealsPurchases'] > df['NumDealsPurchases'].median()

camps = [('Campaign 1','AcceptedCmp1'),('Campaign 2','AcceptedCmp2'),('Campaign 3','AcceptedCmp3'),
         ('Campaign 4','AcceptedCmp4'),('Campaign 5','AcceptedCmp5'),('Last campaign','Response')]
camp = pd.DataFrame([{'Campaign': n, 'Accepted': int(df[c].sum()), 'Acceptance rate %': round(df[c].mean()*100, 1)} for n, c in camps])

ch_cols = {'Store': 'NumStorePurchases', 'Web': 'NumWebPurchases', 'Catalogue': 'NumCatalogPurchases'}
chan = pd.DataFrame([{'Purchase channel': k, 'Purchases': int(df[v].sum())} for k, v in ch_cols.items()])
chan['Share %'] = (chan['Purchases'] / chan['Purchases'].sum() * 100).round(1)
chan = chan.sort_values('Purchases', ascending=False)

seg_spend = df.groupby('SpendQuartile').agg(Customers=('ID','size'), AcceptedAnyPct=('AnyCampaign','mean'),
             AvgSpend=('TotalSpend','mean')).reset_index()
seg_spend['AcceptedAnyPct'] = (seg_spend['AcceptedAnyPct']*100).round(1)
seg_spend['AvgSpend'] = seg_spend['AvgSpend'].round(0)
seg_spend = seg_spend.sort_values('SpendQuartile')
seg_spend.columns = ['Spend quartile','Customers','Accepted at least one campaign %','Average spend']

deals = df.groupby('HadDeals').agg(Customers=('ID','size'), ResponseRate=('Response','mean')).reset_index()
deals['HadDeals'] = deals['HadDeals'].map({True: 'Above-median discount use', False: 'Below-median discount use'})
deals['ResponseRate'] = (deals['ResponseRate']*100).round(1)

country = df.groupby('Country').agg(Customers=('ID','size'), LastCampaignResponse=('Response','mean'),
          AvgSpend=('TotalSpend','mean')).reset_index()
country['LastCampaignResponse'] = (country['LastCampaignResponse']*100).round(1)
country['AvgSpend'] = country['AvgSpend'].round(0)
country = country.sort_values('Customers', ascending=False)

spend_share = (df[mnt].sum() / df['TotalSpend'].sum() * 100).round(1).rename(lambda c: c.replace('Mnt','')).sort_values(ascending=False).reset_index()
spend_share.columns = ['Category', 'Share of spend %']

total_spend = df['TotalSpend'].sum(); median_spend = df['TotalSpend'].median()
any_rate = df['AnyCampaign'].mean()*100
q4 = seg_spend.set_index('Spend quartile')['Accepted at least one campaign %']
kpis = [('Customers (rows)', raw_rows), ('Customers accepting at least one campaign %', round(any_rate,1)),
        ('Total spend over 2 years (currency units)', int(total_spend)), ('Median spend per customer', int(median_spend)),
        ('Total purchases (store, web, catalogue)', int(chan['Purchases'].sum())),
        ('Last campaign acceptance rate %', round(df['Response'].mean()*100,1)),
        ('Income missing (rows)', income_missing), ('Implausible income removed (max value)', int(income_max))]

findings = [
 f"1. Response varied by campaign: from {camp['Acceptance rate %'].min()}% (Campaign 2) to {camp['Acceptance rate %'].max()}% (last campaign). Campaign 2 is the weakest by a wide margin.",
 f"2. Store purchases were {chan.set_index('Purchase channel').loc['Store','Share %']}% of all purchases, web {chan.set_index('Purchase channel').loc['Web','Share %']}%, catalogue {chan.set_index('Purchase channel').loc['Catalogue','Share %']}%.",
 f"3. Discount use did not separate responders: {deals['ResponseRate'].iloc[0]}% vs {deals['ResponseRate'].iloc[1]}% last-campaign response for above- and below-median discount users.",
 f"4. Spend quartile is linked to campaign acceptance: {q4.get('Q4 highest')}% of the highest-spend quartile accepted at least one campaign, against {q4.get('Q1 lowest')}% of the lowest. Spend and offer exposure may overlap, so this is association, not proof that offers caused the spend.",
 "5. Limit: the file has no campaign cost, so ROI and cost per acquisition cannot be calculated. Channel shares show where purchases happen, not what each channel earns.",
]

wb = Workbook(); H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='1F3864')
def write(ws, frame, r0=1):
    for j, c in enumerate(frame.columns, 1):
        cell = ws.cell(row=r0, column=j, value=c); cell.font = H; cell.fill = HF; cell.alignment = Alignment(wrap_text=True)
    for i, row in enumerate(frame.itertuples(index=False), r0+1):
        for j, v in enumerate(row, 1): ws.cell(row=i, column=j, value=v)
    for j in range(1, len(frame.columns)+1): ws.column_dimensions[get_column_letter(j)].width = 28
    return r0 + len(frame)

ws = wb.active; ws.title = 'Summary'
ws['A1'] = 'Campaign response and purchase-channel analysis'; ws['A1'].font = Font(bold=True, size=14)
ws['A2'] = 'Source: Maven Analytics, Marketing Campaign Results (public domain). Customer-level data; no campaign spend.'
hdr = pd.DataFrame(kpis, columns=['Metric','Value']); end = write(ws, hdr, 4)
r = end + 2; ws.cell(row=r, column=1, value='Key findings').font = Font(bold=True)
for k, t in enumerate(findings, r+1): ws.cell(row=k, column=1, value=t)
ws.column_dimensions['A'].width = 95; ws.column_dimensions['B'].width = 18

ws2 = wb.create_sheet('Campaigns'); end2 = write(ws2, camp)
c = BarChart(); c.title = 'Acceptance rate by campaign (%)'; c.y_axis.title = '%'
c.add_data(Reference(ws2, min_col=3, min_row=1, max_row=end2), titles_from_data=True)
c.set_categories(Reference(ws2, min_col=1, min_row=2, max_row=end2)); c.height = 8; c.width = 16; ws2.add_chart(c, 'F2')

write(wb.create_sheet('Channels'), chan)
write(wb.create_sheet('Spend quartiles'), seg_spend)
write(wb.create_sheet('Discount use'), deals)
write(wb.create_sheet('Countries'), country)
write(wb.create_sheet('Spend by category'), spend_share)
dq = pd.DataFrame([('Rows', raw_rows), ('Duplicate IDs', int(df['ID'].duplicated().sum())),
     ('Income missing', income_missing), ('Income outlier removed (>200,000)', int((df['Income']>=200000).sum())),
     ('Countries with fewer than 10 customers', int((country['Customers']<10).sum())),
     ('Note', 'Mexico has 3 customers; treat its rates as unreliable.')], columns=['Check','Result'])
write(wb.create_sheet('Data quality'), dq)
wb.save('Campaign_Response_Analysis.xlsx')
print(camp.to_string(index=False)); print(chan.to_string(index=False)); print(seg_spend.to_string(index=False)); print(deals.to_string(index=False))
print(country.head(8).to_string(index=False)); print(spend_share.head(3).to_string(index=False))
for f in findings: print(f)
