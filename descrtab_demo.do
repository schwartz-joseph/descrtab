* Demo/test script for descrtab.ado
* Reproduces the table from example_descriptives.do using the new command.

cd "[filepath]"
sysuse auto, clear

descrtab, continuous(price mpg trunk weight length) ///
	categorical(rep78 foreign) ///
	labels(price "Vehicle Price" mpg "Miles per Gallon" rep78 "Repair Record 1978") ///
	format(mpg mean "0.???" weight max "#,##0") ///
	using(descriptive_table_test) sheet(table_1) replace

* Chain a second block onto the same table
descrtab, continuous(turn displacement gear_ratio) ///
	using(descriptive_table_test) sheet(table_1) row(`r(nextrow)')

* ---- Version 1.2: side-by-side column blocks ----

* One block per group, plus a Total block
descrtab, continuous(price mpg weight) categorical(rep78) by(foreign) total ///
	nrow missing pvalue labels(price "Vehicle Price") ///
	title("Table 1. Descriptive Statistics by Origin") ///
	notes("Note. p values from one-way ANOVA (continuous) and chi-square tests (categorical).") ///
	using(descriptive_table_by) replace

* Wide longitudinal data: one block per wave (stub + wave number)
clear
set seed 2026
set obs 300
forvalues w = 0/4 {
	gen alcqfi_`w' = rnormal(10 + `w', 3)
	label var alcqfi_`w' "Alcohol quantity-frequency index"
	gen maruse_`w' = runiformint(0, 2)
	label var maruse_`w' "Marijuana use"
}
label define maruse 0 "None" 1 "Occasional" 2 "Regular"
label values maruse_* maruse
replace alcqfi_4 = . in 1/45
replace maruse_4 = . in 1/45
descrtab, continuous(alcqfi_) categorical(maruse_) waves(0/4) nrow missing ///
	wavelabels("Baseline" "6 Months" "12 Months" "18 Months" "24 Months") ///
	using(descriptive_table_waves) replace
