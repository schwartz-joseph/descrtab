{smcl}
{* *! version 1.2.0  2026-12-07}{...}
{pstd}Version 1.2.0, 2026-12-07{p_end}

{title:Title}

{phang}
{bf:descrtab} {hline 2} Write a descriptives table (mean/SD/min/max for
continuous variables, %/n for categorical variables) directly to Excel.

{title:Syntax}

{p 8 17 2}
{cmd:descrtab} {ifin} {cmd:,}
[{cmd:continuous(}{it:varlist}{cmd:)}]
[{cmd:categorical(}{it:varlist}{cmd:)}]
[{cmd:order(}{it:varlist}{cmd:)}]
[{cmd:labels(}{it:varname} {cmd:"}{it:text}{cmd:"} {it:varname} {cmd:"}{it:text}{cmd:"} {it:...}{cmd:)}]
{cmd:using(}{it:filename}{cmd:)}
[{cmd:sheet(}{it:sheetname}{cmd:)}]
[{cmd:replace}]
[{cmd:row(}{it:#}{cmd:)}]
[{cmd:decform(}{it:string}{cmd:)}]
[{cmd:intform(}{it:string}{cmd:)}]
[{cmd:format(}{it:varname} {it:stat} {cmd:"}{it:numfmt}{cmd:"} {it:varname} {it:stat} {cmd:"}{it:numfmt}{cmd:"} {it:...}{cmd:)}]
[{cmd:by(}{it:varname}{cmd:)} [{cmd:total} {cmd:pvalue}] | {cmd:waves(}{it:numlist}{cmd:)} [{cmd:wavelabels(}{cmd:"}{it:text}{cmd:"} {it:...}{cmd:)}]]
[{cmd:nrow}]
[{cmd:missing}]
[{cmd:title(}{cmd:"}{it:text}{cmd:"}{cmd:)}]
[{cmd:notes(}{cmd:"}{it:text}{cmd:"} {cmd:"}{it:text}{cmd:"} {it:...}{cmd:)}]

{p 4 4 2}
At least one of {cmd:continuous()} / {cmd:categorical()} must be given.
By default, continuous variables are written first (in the order listed),
then categorical variables. Use {cmd:order()} to control the exact row
order instead. {cmd:by()} and {cmd:waves()} cannot be combined.

{title:Description}

{pstd}
{cmd:descrtab} automates the loop-and-matrix workflow used to build a
publication-style descriptives table in Excel: for each continuous variable
it reports the mean, SD, min, and max; for each categorical variable it
reports the percent and n in each category, preceded by a bolded row
showing the variable's label. Row labels use each variable's
{cmd:variable label} when one is defined, falling back to the variable
name otherwise.

{title:Options}

{phang}{cmd:continuous(varlist)} numeric variables to summarize with
mean/SD/min/max.

{phang}{cmd:categorical(varlist)} variables to tabulate with %/n per
category (the "Total" row is dropped automatically).

{phang}{cmd:order(varlist)} controls the row order of the table. Must
contain exactly the variables given in {cmd:continuous()} and
{cmd:categorical()} (each variable in one or the other, not both). If
omitted, defaults to continuous variables first, then categorical.

{phang}{cmd:labels(varname "text" varname "text" ...)} overrides the row
label shown for specific variables, taking priority over that variable's
{cmd:variable label} (and over the variable name). Only variables that
need a custom display name need to be listed; every other variable still
falls back to its variable label, or its name if no label exists.

{phang}{cmd:using(filename)} required. Excel file to write to (passed to
{helpb putexcel}).

{phang}{cmd:sheet(sheetname)} worksheet name. Default is {cmd:Table1}.

{phang}{cmd:replace} start a new sheet with the header row (B1:E1 =
"Mean/%", "SD/n", "Min", "Max") and overwrite any existing sheet of the
same name. Omit this option to append below an existing sheet (uses
{cmd:putexcel ... modify}).

{phang}{cmd:row(#)} spreadsheet row to start writing at. Default is 2 (row
1 is the header). Use this together with the {cmd:r(nextrow)} return value
to chain multiple {cmd:descrtab} calls into one table -- e.g. run a
{cmd:categorical()} block, then a further {cmd:continuous()} block starting
at {cmd:row(`r(nextrow)')}.

{phang}{cmd:decform(string)} number format for means/SDs and percents.
Default is {cmd:.000} (percents automatically get a trailing {cmd:%}).

{phang}{cmd:intform(string)} number format for min/max/n. Default is
{cmd:0}.

{phang}{cmd:format(varname stat "numfmt" ...)} overrides {cmd:decform()}/
{cmd:intform()} for one specific cell of one specific variable, taking
priority over the defaults. {it:stat} is one of {cmd:mean}, {cmd:sd},
{cmd:min}, or {cmd:max} for a variable in {cmd:continuous()}, or {cmd:pct}
or {cmd:n} for a variable in {cmd:categorical()}. {it:numfmt} can be any
valid Excel number-format string, including custom formats such as
{cmd:"0.???"} or fraction formats like {cmd:"# ?/?"} -- it is passed
through to {helpb putexcel}'s {cmd:nformat()} as-is. Only the cells you
list are overridden; every other cell still uses {cmd:decform()}/
{cmd:intform()}. Example:
{cmd:format(mpg mean "0.???" weight max "#,##0")}.

{phang}{cmd:nrow} adds an {cmd:N} row at the top of the table. In the
single-block layout it is the number of observations in the sample
({cmd:if}/{cmd:in}). With {cmd:by()} it is each group's size; with
{cmd:waves()} it is the number of cases with data on at least one of the
table's variables in that wave.

{phang}{cmd:missing} adds a {cmd:Missing} row under each variable with the
percent and number of cases missing on it. The percent is of all cases in
the sample (or in the group, with {cmd:by()}), so across {cmd:waves()} it
shows attrition. Category percents above it still use nonmissing cases
only.

{phang}{cmd:title("text")} writes a bold title in cell A1 and moves the
header row(s) down one row. Requires {cmd:replace}.

{phang}{cmd:notes("text" "text" ...)} writes each note on its own row in
column A, directly below the table. {cmd:r(nextrow)} then points below the
notes, so put notes on the last call when chaining.

{dlgtab:Side-by-side columns (version 1.2)}

{pstd}
By default the table has one block of columns (B to E). {cmd:by()} and
{cmd:waves()} instead write one block of four columns ({cmd:Mean/%},
{cmd:SD/n}, {cmd:Min}, {cmd:Max}) per group or per wave, side by side,
with the row labels written once in column A. With {cmd:replace}, row 1
holds each block's header (merged and centered across its four columns)
and row 2 the column names, so data start at row 3 by default. Column
letters are generated from the block number, so the table can run past
column Z (up to ZZ).

{phang}{cmd:by(varname)} writes one block per value of {it:varname}
(numeric or string, including decimal values). Headers use the value
labels when they exist.
Observations missing on {it:varname} are left out.

{phang}{cmd:total} adds a final {cmd:Total} block (all observations with a
nonmissing {cmd:by()} value). Requires {cmd:by()}.

{phang}{cmd:pvalue} adds a {it:p} column after the last block, testing
whether each variable differs across the {cmd:by()} groups (the Total block
is not part of the test). Continuous variables use a one-way ANOVA, which
equals the equal-variance t test when there are two groups; categorical
variables use a Pearson chi-square test, shown on the variable's label
row. Values below .001 display as "<.001". Chi-square results with small
expected cell counts, and ANOVA results for skewed variables, should be
checked with a more suitable test. Requires {cmd:by()} with at least two
groups.

{phang}{cmd:waves(numlist)} is for wide longitudinal data. In this mode
{cmd:continuous()}, {cmd:categorical()} and {cmd:order()} take variable
{it:stubs}, and the variable for wave {it:w} is {it:stub}{it:w}: with
{cmd:continuous(alcqfi_)} and {cmd:waves(0/10)}, the blocks summarize
{cmd:alcqfi_0}, {cmd:alcqfi_1}, ..., {cmd:alcqfi_10}. A wave whose
variable does not exist is left blank. Row labels come from
{cmd:labels()} or else the first wave's variable label. Each wave uses all
its nonmissing observations (no listwise deletion across waves).

{phang}{cmd:wavelabels("text" "text" ...)} headers for the wave blocks, in
the order of {cmd:waves()}, e.g.
{cmd:wavelabels("Baseline" "6 Months" "12 Months")}. Waves without a label
are headed "Wave {it:w}". Requires {cmd:waves()}.

{pstd}
In block mode, categorical rows list every category that occurs in any
block, so the rows line up; a category absent from a block shows 0% and
0. Percents use each block's nonmissing observations as the denominator.
{cmd:labels()}, {cmd:format()}, {cmd:decform()}, {cmd:intform()},
{cmd:row()} and {cmd:if}/{cmd:in} work as in the single-block layout.

{title:Stored results}

{pstd}
{cmd:descrtab} stores the following in {cmd:r()}:

{synoptset 20 tabbed}{...}
{p2col 5 20 24 2: Scalars}{p_end}
{synopt:{cmd:r(nextrow)}}next unused spreadsheet row (pass to {cmd:row()}
on a subsequent call to continue the table){p_end}
{p2col 5 20 24 2: Macros}{p_end}
{synopt:{cmd:r(lastcol)}}last column written ({cmd:by()} and {cmd:waves()}
only){p_end}

{title:Examples}

{phang}{cmd:. sysuse auto, clear}{p_end}

{phang}{cmd:. descrtab, continuous(price mpg trunk weight length) ///}{p_end}
{phang2}{cmd:categorical(rep78 foreign) using(descriptive_table) ///}{p_end}
{phang2}{cmd:sheet(table_1) replace}{p_end}

{phang}{cmd:. local nr = r(nextrow)}{p_end}

{phang}{cmd:. descrtab, continuous(turn displacement gear_ratio) ///}{p_end}
{phang2}{cmd:using(descriptive_table) sheet(table_1) row(`nr')}{p_end}

{pstd}Side by side by group, with a total column:{p_end}

{phang}{cmd:. descrtab, continuous(price mpg) categorical(rep78) by(foreign) total ///}{p_end}
{phang2}{cmd:nrow missing pvalue title("Table 1. Descriptive Statistics by Origin") ///}{p_end}
{phang2}{cmd:notes("Note. p values from ANOVA and chi-square tests.") ///}{p_end}
{phang2}{cmd:using(table_by_origin) replace}{p_end}

{pstd}Wide longitudinal data, one block per wave (stubs alcqfi_0 ... alcqfi_10):{p_end}

{phang}{cmd:. descrtab, continuous(alcqfi_ walden) categorical(maruse_) ///}{p_end}
{phang2}{cmd:waves(0/10) wavelabels("Baseline" "6 Months" "12 Months") ///}{p_end}
{phang2}{cmd:using(table_waves) replace}{p_end}

{title:Citation}

{pstd}If you use {cmd:descrtab} in a publication, please cite it (APA 7th
edition format) as:{p_end}

{p 8 12 2}
Schwartz, J. A. (2026). {it:descrtab} [Computer software].
GitHub. https://github.com/schwartz-joseph/descrtab
{p_end}

{title:Author}

{pstd}Joseph A. Schwartz{p_end}
{pstd}Website: {browse "https://josephaschwartz.com":josephaschwartz.com}{p_end}
{pstd}GitHub: {browse "https://github.com/schwartz-joseph":github.com/schwartz-joseph}{p_end}
