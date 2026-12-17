# Excel practical interview preparation – question and formula reference

Use the questions workbook first. This reference contains answers: consult it only after attempting each exercise.
The source data are synthetic. Formula text is in English Excel syntax; regional settings may use different argument separators. Start each exercise from an untouched copy unless instructed otherwise.

## Chapter 1: Data import

In this chapter, you will learn to:
- Import CSV files and create structured Excel tables.
- Count numeric entries and sort complete records.

### Q01 — Import a CSV file
Worksheet: Raw.
Expected check: 4 columns; 6 data rows

### Q02 — Convert the data into a table
Worksheet: Raw.
Expected check: Headers enabled

### Q03 — Count numeric age records
Worksheet: Raw; answer cell: J4.
Formula: `=COUNT(C2:C7)`
Expected check: 5

### Q04 — Sort ages from smallest to largest
Worksheet: People.
Expected check: 17 to 63

## Chapter 2: Data cleaning

In this chapter, you will learn to:
- Clean text and identify missing or duplicate records.
- Flag invalid values and prevent future input errors.

### Q05 — Remove extra spaces in a region name
Worksheet: Raw; answer cell: J5.
Formula: `=TRIM(B2)`
Expected check: North

### Q06 — Count missing ages
Worksheet: Raw; answer cell: J6.
Formula: `=COUNTBLANK(C2:C7)`
Expected check: 1

### Q07 — Identify a repeated identifier
Worksheet: Raw; answer cell: J7.
Formula: `=COUNTIF($A$2:$A$7,A3)`
Expected check: 2

### Q08 — Flag an invalid age
Worksheet: Raw; answer cell: J8.
Formula: `=IF(OR(C6<0,C6>120),"Review","OK")`
Expected check: Review

### Q09 — Prevent invalid future age entries
Worksheet: Raw.
Expected check: Between 0 and 120

## Chapter 3: Mathematical and logical functions

In this chapter, you will learn to:
- Summarise income using SUM and AVERAGE.
- Apply IF, AND and error handling to practical decisions.

### Q10 — Calculate total recorded income
Worksheet: People; answer cell: J3.
Formula: `=SUM(E2:E11)`
Expected check: 2,710

### Q11 — Calculate average income
Worksheet: People; answer cell: J4.
Formula: `=AVERAGE(E2:E11)`
Expected check: 271.00

### Q12 — Classify the first person as adult or child
Worksheet: People; answer cell: J5.
Formula: `=IF(D2>=Settings!$B$2,"Adult","Child")`
Expected check: Adult

### Q13 — Flag employed people working 40 hours or more
Worksheet: People; answer cell: J6.
Formula: `=IF(AND(F2="Employed",H2>=40),"Yes","No")`
Expected check: Yes

### Q14 — Handle a zero denominator safely
Worksheet: People; answer cell: J7.
Formula: `=IFERROR(E4/H4,"Not defined")`
Expected check: Not defined

## Chapter 4: Conditional calculations

In this chapter, you will learn to:
- Count, sum and average records using conditions.
- Retrieve matching values with a lookup.

### Q15 — Count unemployed people
Worksheet: People; answer cell: J8.
Formula: `=COUNTIF(F2:F11,"Unemployed")`
Expected check: 3

### Q16 — Count employed women
Worksheet: People; answer cell: J9.
Formula: `=COUNTIFS(C2:C11,"F",F2:F11,"Employed")`
Expected check: 3

### Q17 — Total income in the North
Worksheet: People; answer cell: J10.
Formula: `=SUMIF(B2:B11,"North",E2:E11)`
Expected check: 860

### Q18 — Mean income of employed women
Worksheet: People; answer cell: J11.
Formula: `=AVERAGEIFS(E2:E11,C2:C11,"F",F2:F11,"Employed")`
Expected check: 493.33

### Q19 — Find the first person’s region code
Worksheet: People; answer cell: J12.
Formula: `=VLOOKUP(B2,Lookup!$A$2:$B$4,2,FALSE)`
Expected check: N01

## Chapter 5: Descriptive statistics

In this chapter, you will learn to:
- Measure centre and variability in a dataset.
- Calculate quartiles and identify potential outliers.

### Q20 — Find the median age
Worksheet: People; answer cell: J13.
Formula: `=MEDIAN(D2:D11)`
Expected check: 29.50

### Q21 — Calculate sample standard deviation of age
Worksheet: People; answer cell: J14.
Formula: `=STDEV.S(D2:D11)`
Expected check: 15.46

### Q22 — Calculate sample variance of age
Worksheet: People; answer cell: J15.
Formula: `=VAR.S(D2:D11)`
Expected check: 239.12

### Q23 — Calculate the age range
Worksheet: People; answer cell: J16.
Formula: `=MAX(D2:D11)-MIN(D2:D11)`
Expected check: 46

### Q24 — Calculate the interquartile range
Worksheet: People; answer cell: J17.
Formula: `=QUARTILE.INC(D2:D11,3)-QUARTILE.INC(D2:D11,1)`
Expected check: 18.00

### Q25 — Find the upper Tukey outlier fence
Worksheet: People; answer cell: J18.
Formula: `=QUARTILE.INC(D2:D11,3)+1.5*(QUARTILE.INC(D2:D11,3)-QUARTILE.INC(D2:D11,1))`
Expected check: 67.50

## Chapter 6: Demographic and economic indicators

In this chapter, you will learn to:
- Calculate population growth, density and shares.
- Measure year-on-year inflation using price indices.

### Q26 — Calculate North population growth
Worksheet: Regions; answer cell: J2.
Formula: `=(C2-B2)/B2`
Expected check: 50.00%

### Q27 — Calculate compound annual population growth
Worksheet: Regions; answer cell: J3.
Formula: `=(C2/B2)^(1/10)-1`
Expected check: 4.14%

### Q28 — Calculate North population density
Worksheet: Regions; answer cell: J4.
Formula: `=C2/D2`
Expected check: 300

### Q29 — Calculate North share of the 2022 total
Worksheet: Regions; answer cell: J5.
Formula: `=C2/SUM($C$2:$C$4)`
Expected check: 44.44%

### Q30 — Calculate year-on-year January inflation
Worksheet: CPI; answer cell: J2.
Formula: `=(C2-B2)/B2`
Expected check: 5.00%

## Chapter 7: Survey analysis

In this chapter, you will learn to:
- Calculate weighted survey indicators.
- Estimate sample size and a confidence margin.

### Q31 — Calculate weighted mean income
Worksheet: People; answer cell: J19.
Formula: `=SUMPRODUCT(E2:E11,G2:G11)/SUM(G2:G11)`
Expected check: 246.47

### Q32 — Calculate weighted unemployment rate
Worksheet: People; answer cell: J20.
Formula: `=SUMIF(F2:F11,"Unemployed",G2:G11)/(SUMIF(F2:F11,"Employed",G2:G11)+SUMIF(F2:F11,"Unemployed",G2:G11))`
Expected check: 42.86%

### Q33 — Estimate a simple random sample size
Worksheet: Settings; answer cell: J2.
Formula: `=ROUNDUP(B5^2*B6*(1-B6)/B7^2,0)`
Expected check: 385

### Q34 — Calculate a 95% mean confidence margin
Worksheet: People; answer cell: J21.
Formula: `=CONFIDENCE.T(Settings!B4,STDEV.S(D2:D11),COUNT(D2:D11))`
Expected check: 11.06

## Chapter 8: PivotTables

In this chapter, you will learn to:
- Summarise records and compare groups in PivotTables.
- Calculate regional averages and percentage shares.

### Q35 — Summarise counts by region
Worksheet: People.
Expected check: North 4 | South 3 | East 3

### Q36 — Cross-tabulate region and labour status
Worksheet: People.
Order of counts: employed, unemployed, inactive.
Expected check: North 2/1/1 | South 1/2/0 | East 2/0/1

### Q37 — Show mean income by region
Worksheet: People.
Expected check: North 215 | South 160 | East 456.67

### Q38 — Display region shares of all records
Worksheet: People.
Expected check: North 40% | South 30% | East 30%

## Chapter 9: Visualisation

In this chapter, you will learn to:
- Create column, line, histogram and scatter charts.
- Read patterns and choose the right chart for the data.

### Q39 — Compare current population across regions
Worksheet: Regions.
Expected check: North is largest: 180,000

### Q40 — Visualise current CPI over time
Worksheet: CPI.
Expected check: 105 to 109 index points

### Q41 — Examine the distribution of age
Worksheet: People.
For a finished chart, replace the default title with Age Distribution. No numerical point labels are required.
Expected check: 10 observations

### Q42 — Visualise the hours–score relationship
Worksheet: Study.
Expected check: Positive association

## Chapter 10: Statistical inference

In this chapter, you will learn to:
- Measure correlation and fit a simple regression.
- Interpret t-test and chi-square test results.

### Q43 — Calculate Pearson correlation
Worksheet: Study; answer cell: J3.
Formula: `=CORREL(A2:A7,B2:B7)`
Expected check: 0.998

### Q44 — Estimate the linear regression slope
Worksheet: Study; answer cell: J4.
Formula: `=SLOPE(B2:B7,A2:A7)`
Expected check: 4.71

### Q45 — Calculate regression R-squared
Worksheet: Study; answer cell: J5.
Formula: `=RSQ(B2:B7,A2:A7)`
Expected check: 99.51%

### Q46 — Compare two independent group means
Worksheet: Study; answer cell: J6.
Formula: `=T.TEST(C2:C7,D2:D7,2,3)`
Expected check: 0.1481

### Q47 — Test association between sex and employment
Worksheet: Test; answer cell: J2.
Formula: `=CHISQ.TEST(B2:C3,B6:C7)`
Use Pearson chi-square without continuity correction; check the expected-count and independence assumptions.
Expected check: 0.0291

## Chapter 11: Reporting and validation

In this chapter, you will learn to:
- Reconcile totals and rank regional populations.
- Write accurate, evidence-based statistical conclusions.

### Q48 — Reconcile regional population totals
Worksheet: Regions; answer cell: J7.
Formula: `=SUM(C2:C4)`
Expected check: 405,000

### Q49 — Rank regions by current population
Worksheet: Regions; answer cell: J8.
Formula: `=RANK.EQ(C2,$C$2:$C$4,0)`
Expected check: 1

### Q50 — Write a defensible statistical conclusion
Worksheet: Regions; answer cell: J9.
Formula: `=(C2-B2)/B2`
Expected check: North grew 50% from 2012 to 2022.

