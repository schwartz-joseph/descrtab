*! version 1.2.0  2026-12-07
cap program drop descrtab
program define descrtab, rclass

	syntax [if] [in] [, Continuous(string) CATegorical(string) ///
		ORDER(string) USING(string) SHEET(string) REPLACE ROW(integer -1) ///
		DECForm(string) INTForm(string) LABels(string asis) ///
		FORMat(string asis) BY(varname) TOTal WAVEs(numlist integer >=0) ///
		WAVELabels(string asis) NROW MISSing TItle(string) ///
		NOTEs(string asis) PVALue ]

	if `"`using'"' == "" {
		di as error "using() is required -- specify the Excel filename to write to"
		exit 198
	}
	if `"`continuous'"' == "" & `"`categorical'"' == "" {
		di as error "must specify continuous() and/or categorical()"
		exit 198
	}
	if "`by'" != "" & "`waves'" != "" {
		di as error "by() and waves() cannot be combined"
		exit 198
	}
	if "`total'" != "" & "`by'" == "" {
		di as error "total requires by()"
		exit 198
	}
	if `"`wavelabels'"' != "" & "`waves'" == "" {
		di as error "wavelabels() requires waves()"
		exit 198
	}
	if "`pvalue'" != "" & "`by'" == "" {
		di as error "pvalue requires by()"
		exit 198
	}
	if `"`title'"' != "" & "`replace'" == "" {
		di as error "title() requires replace (the title goes in row 1 of a new sheet)"
		exit 198
	}
	if `"`sheet'"' == "" local sheet "Table1"
	if `"`decform'"' == "" local decform ".000"
	if `"`intform'"' == "" local intform "0"

	* In waves() mode, continuous()/categorical()/order() hold variable STUBS:
	* stub + wave number = variable name (alcqfi_ + 3 = alcqfi_3).
	* Otherwise they are ordinary varlists (abbreviations and wildcards allowed).
	if "`waves'" == "" {
		if `"`continuous'"' != "" {
			unab continuous : `continuous'
			confirm numeric variable `continuous'
		}
		if `"`categorical'"' != "" unab categorical : `categorical'
		if `"`order'"' != "" unab order : `order'
	}
	else {
		foreach s in `continuous' `categorical' {
			local found 0
			foreach w of local waves {
				capture confirm variable `s'`w', exact
				if !_rc local ++found
			}
			if !`found' {
				di as error "no variables `s'# found for any wave in waves(`waves')"
				exit 111
			}
		}
		foreach s of local continuous {
			foreach w of local waves {
				capture confirm variable `s'`w', exact
				if !_rc confirm numeric variable `s'`w', exact
			}
		}
	}

	* default order: continuous vars (in the order listed), then categorical
	if `"`order'"' == "" local order `continuous' `categorical'

	* parse labels(varname "display text" varname "display text" ...)
	local displayrest `"`labels'"'
	while `"`displayrest'"' != "" {
		gettoken lname displayrest : displayrest
		gettoken ltext displayrest : displayrest
		local custlbl_`lname' `"`ltext'"'
		local incontin : list lname in continuous
		local incat : list lname in categorical
		if !`incontin' & !`incat' {
			di as error "`lname' in labels() must also appear in continuous() or categorical()"
			exit 198
		}
	}

	* parse format(varname stat "numformat" varname stat "numformat" ...)
	* stat is one of mean/sd/min/max (continuous) or pct/n (categorical);
	* overrides decform()/intform() for that one cell only. Any valid Excel
	* number format string is allowed, e.g. "0.???" or "# ?/?".
	local fmtrest `"`format'"'
	while `"`fmtrest'"' != "" {
		gettoken fname fmtrest : fmtrest
		gettoken fstat fmtrest : fmtrest
		gettoken fnum  fmtrest : fmtrest
		local fstat = lower(`"`fstat'"')

		local incontin : list fname in continuous
		local incat : list fname in categorical
		if !`incontin' & !`incat' {
			di as error "`fname' in format() must also appear in continuous() or categorical()"
			exit 198
		}
		if `incontin' {
			if !inlist(`"`fstat'"', "mean", "sd", "min", "max") {
				di as error "format() stat for `fname' must be mean, sd, min, or max (`fname' is in continuous())"
				exit 198
			}
		}
		else {
			if !inlist(`"`fstat'"', "pct", "n") {
				di as error "format() stat for `fname' must be pct or n (`fname' is in categorical())"
				exit 198
			}
		}
		local custfmt_`fname'_`fstat' `"`fnum'"'
	}

	foreach v of local order {
		local incontin : list v in continuous
		local incat : list v in categorical
		if `incontin' & `incat' {
			di as error "`v' cannot appear in both continuous() and categorical()"
			exit 198
		}
		if !`incontin' & !`incat' {
			di as error "`v' in order() must also appear in continuous() or categorical()"
			exit 198
		}
	}

	local ifin `if' `in'

	* ============= Side-by-side column blocks: by() groups or waves() =============
	if "`by'`waves'" != "" {
		_descrtab_blocks `ifin', continuous(`continuous') categorical(`categorical') ///
			order(`order') using(`using') sheet(`sheet') `replace' row(`row') ///
			decform(`decform') intform(`intform') by(`by') `total' waves(`waves') ///
			wavelabels(`wavelabels') lblstash(`labels') fmtstash(`format') ///
			`nrow' `missing' title(`"`title'"') notes(`notes') `pvalue'
		return add
		exit
	}

	* ========================= Single-block layout (as in 1.1) =========================
	marksample touse, novarlist
	local h1 = 1 + (`"`title'"' != "")
	if `row' == -1 local row = `h1' + 1

	* Set up the workbook / header row (row 2 if there is a title in row 1)
	if "`replace'" != "" {
		putexcel set `"`using'"', sheet(`"`sheet'"') replace
		if `"`title'"' != "" putexcel A1 = `"`title'"', bold
		putexcel B`h1' = "Mean/%"
		putexcel C`h1' = "SD/n"
		putexcel D`h1' = "Min"
		putexcel E`h1' = "Max"
	}
	else {
		putexcel set `"`using'"', sheet(`"`sheet'"') modify
	}

	local r = `row'
	quietly count if `touse'
	local nall = r(N)

	if "`nrow'" != "" {
		putexcel A`r' = "N"
		putexcel B`r' = (`nall'), nformat(`intform')
		local ++r
	}

	* ---- Write each variable in order(), as continuous or categorical ----
	foreach v of local order {
		local incontin : list v in continuous

		if `incontin' {
			quietly estpost summarize `v' `ifin'
			tempname mn sd mn2 mx
			matrix `mn'  = e(mean)'
			matrix `sd'  = e(sd)'
			matrix `mn2' = e(min)'
			matrix `mx'  = e(max)'

			local vlab : variable label `v'
			if `"`custlbl_`v''"' != "" local vlab `"`custlbl_`v''"'
			else if `"`vlab'"' == "" local vlab "`v'"
			matrix rownames `mn' = `"`vlab'"'

			local fmt_mean `"`decform'"'
			if `"`custfmt_`v'_mean'"' != "" local fmt_mean `"`custfmt_`v'_mean'"'
			local fmt_sd `"`decform'"'
			if `"`custfmt_`v'_sd'"' != "" local fmt_sd `"`custfmt_`v'_sd'"'
			local fmt_min `"`intform'"'
			if `"`custfmt_`v'_min'"' != "" local fmt_min `"`custfmt_`v'_min'"'
			local fmt_max `"`intform'"'
			if `"`custfmt_`v'_max'"' != "" local fmt_max `"`custfmt_`v'_max'"'

			putexcel A`r' = matrix(`mn'), rownames nformat(`fmt_mean')
			putexcel C`r' = matrix(`sd'), nformat(`fmt_sd')
			putexcel D`r' = matrix(`mn2'), nformat(`fmt_min')
			putexcel E`r' = matrix(`mx'), nformat(`fmt_max')

			local ++r
		}
		else {
			local vlab : variable label `v'
			if `"`custlbl_`v''"' != "" local vlab `"`custlbl_`v''"'
			else if `"`vlab'"' == "" local vlab "`v'"

			putexcel A`r' = `"`vlab'"', bold
			local ++r

			quietly estpost tabulate `v' `ifin'
			tempname pct b
			matrix `pct' = e(pct)'
			matrix `b'   = e(b)'
			local nrows = e(r)
			matrix `pct' = `pct'[1..`nrows',1]
			matrix `b'   = `b'[1..`nrows',1]

			local fmt_n `"`intform'"'
			if `"`custfmt_`v'_n'"' != "" local fmt_n `"`custfmt_`v'_n'"'

			if `"`custfmt_`v'_pct'"' != "" {
				putexcel A`r' = matrix(`pct'), rownames nformat(`custfmt_`v'_pct'')
			}
			else {
				putexcel A`r' = matrix(`pct'), rownames nformat(`decform'"%")
			}
			putexcel C`r' = matrix(`b'), nformat(`fmt_n')

			local r = `r' + `nrows'
		}

		if "`missing'" != "" & `nall' > 0 {
			quietly count if `touse' & missing(`v')
			local nm = r(N)
			putexcel A`r' = "Missing"
			putexcel B`r' = (100 * `nm' / `nall'), nformat(`decform'"%")
			putexcel C`r' = (`nm'), nformat(`intform')
			local ++r
		}
	}

	_descrtab_notes `r' `notes'
	local r = r(nextrow)

	return scalar nextrow = `r'

end


* Excel column letters from a column number (1 = A, 26 = Z, 27 = AA, ... 702 = ZZ).
* Same idea as char(64 + n), extended past column Z.
cap program drop _descrtab_col
program define _descrtab_col, rclass
	args n
	if `n' < 1 | `n' > 702 {
		di as error "descrtab: column number `n' is outside A to ZZ"
		exit 198
	}
	if `n' <= 26 local L = char(64 + `n')
	else local L = char(64 + floor((`n' - 1) / 26)) + char(65 + mod(`n' - 1, 26))
	return local col "`L'"
end


* Writes one block of columns per group (by) or per wave (waves).
* Each block holds Mean/% | SD/n | Min | Max; row labels sit once in column A.
cap program drop _descrtab_blocks
program define _descrtab_blocks, rclass
	syntax [if] [in], USING(string) SHEET(string) ROW(integer) ///
		DECForm(string) INTForm(string) [Continuous(string) CATegorical(string) ///
		ORDER(string) REPLACE BY(string) TOTal WAVEs(string) ///
		WAVELabels(string asis) LBLstash(string asis) FMTstash(string asis) ///
		NROW MISSing TItle(string) NOTEs(string asis) PVALue]

	marksample touse, novarlist

	* re-parse custom labels and formats (already validated by descrtab)
	local rest `"`lblstash'"'
	while `"`rest'"' != "" {
		gettoken a rest : rest
		gettoken b rest : rest
		local custlbl_`a' `"`b'"'
	}
	local rest `"`fmtstash'"'
	while `"`rest'"' != "" {
		gettoken a rest : rest
		gettoken b rest : rest
		gettoken c rest : rest
		local b = lower(`"`b'"')
		local custfmt_`a'_`b' `"`c'"'
	}

	* ---- Define the blocks: cond_k (subset), suf_k (wave suffix), head_k (header) ----
	local K 0
	if "`by'" != "" {
		* groups are numbered 1..G by egen, so decimal and string values match exactly
		tempvar grp obsno
		quietly egen `grp' = group(`by') if `touse'
		quietly gen long `obsno' = _n
		quietly summarize `grp', meanonly
		local G = cond(missing(r(max)), 0, r(max))
		capture confirm numeric variable `by'
		local isnum = !_rc
		local bvl : value label `by'
		forvalues g = 1/`G' {
			local ++K
			local cond_`K' "& `grp' == `g'"
			local suf_`K' ""
			quietly summarize `obsno' if `grp' == `g', meanonly
			local first = r(min)
			if `isnum' {
				local val = `by'[`first']
				if "`bvl'" != "" & `val' == round(`val') local head_`K' : label `bvl' `val'
				else local head_`K' = "`by' = " + strtrim(string(`by'[`first'], "%9.0g"))
			}
			else local head_`K' = `by'[`first']
		}
		if `G' == 0 {
			di as error "no nonmissing values of `by' in the sample"
			exit 2000
		}
		if "`pvalue'" != "" & `G' < 2 {
			di as error "pvalue needs at least two groups in by(`by')"
			exit 2001
		}
		if "`total'" != "" {
			local ++K
			local cond_`K' "& `grp' < ."
			local head_`K' "Total"
			local suf_`K' ""
		}
	}
	else {
		local i 0
		foreach w of local waves {
			local ++K
			local ++i
			local cond_`K' ""
			local suf_`K' "`w'"
			local wl : word `i' of `wavelabels'
			if `"`wl'"' != "" local head_`K' `"`wl'"'
			else local head_`K' "Wave `w'"
		}
	}

	* column letters for every block (block k starts at column 2 + 4(k-1)), then the p column
	forvalues k = 1/`K' {
		local c0 = 2 + 4 * (`k' - 1)
		forvalues j = 0/3 {
			_descrtab_col `= `c0' + `j''
			local col_`k'_`j' `r(col)'
		}
	}
	local lastcol `col_`K'_3'
	if "`pvalue'" != "" {
		_descrtab_col `= 2 + 4 * `K''
		local pcol `r(col)'
		local lastcol `pcol'
	}
	local pf `"[<0.001]"<.001";.000"'

	* ---- Workbook, optional title, and the two header rows ----
	local h1 = 1 + (`"`title'"' != "")
	local h2 = `h1' + 1
	if "`replace'" != "" {
		putexcel set `"`using'"', sheet(`"`sheet'"') replace
		if `"`title'"' != "" quietly putexcel A1 = `"`title'"', bold
		forvalues k = 1/`K' {
			quietly putexcel `col_`k'_0'`h1':`col_`k'_3'`h1' = `"`head_`k''"', merge hcenter bold
			quietly putexcel `col_`k'_0'`h2' = "Mean/%", hcenter
			quietly putexcel `col_`k'_1'`h2' = "SD/n", hcenter
			quietly putexcel `col_`k'_2'`h2' = "Min", hcenter
			quietly putexcel `col_`k'_3'`h2' = "Max", hcenter
		}
		if "`pvalue'" != "" quietly putexcel `pcol'`h2' = "p", hcenter italic
	}
	else {
		putexcel set `"`using'"', sheet(`"`sheet'"') modify
	}
	if `row' == -1 local row = `h2' + 1

	* base N per block: the group (by) or the whole sample (waves); missing percents use it
	forvalues k = 1/`K' {
		quietly count if `touse' `cond_`k''
		local nbase_`k' = r(N)
	}

	local r = `row'
	tempname sm ss smin smax

	* ---- optional N row ----
	if "`nrow'" != "" {
		quietly putexcel A`r' = "N"
		forvalues k = 1/`K' {
			if "`by'" != "" local nk `nbase_`k''
			else {
				* waves: cases with data on at least one table variable in that wave
				local xs
				foreach v of local order {
					capture confirm variable `v'`suf_`k'', exact
					if !_rc local xs `xs' `v'`suf_`k''
				}
				local nk 0
				if "`xs'" != "" {
					tempvar anyk
					quietly egen `anyk' = rownonmiss(`xs'), strok
					quietly count if `touse' & `anyk' > 0
					local nk = r(N)
					drop `anyk'
				}
			}
			quietly putexcel `col_`k'_0'`r' = (`nk'), nformat(`intform')
		}
		local ++r
	}

	foreach v of local order {
		local incontin : list v in continuous

		* row label: labels() text, else the variable label (first wave that has one), else the name
		local vlab `"`custlbl_`v''"'
		if `"`vlab'"' == "" {
			forvalues k = 1/`K' {
				capture confirm variable `v'`suf_`k'', exact
				if !_rc & `"`vlab'"' == "" local vlab : variable label `v'`suf_`k''
			}
		}
		if `"`vlab'"' == "" local vlab "`v'"

		local fp `"`decform'"%""'
		if `"`custfmt_`v'_pct'"' != "" local fp `"`custfmt_`v'_pct'"'
		local fn `"`intform'"'
		if `"`custfmt_`v'_n'"' != "" local fn `"`custfmt_`v'_n'"'

		if `incontin' {
			local fm `"`decform'"'
			if `"`custfmt_`v'_mean'"' != "" local fm `"`custfmt_`v'_mean'"'
			local fs `"`decform'"'
			if `"`custfmt_`v'_sd'"' != "" local fs `"`custfmt_`v'_sd'"'
			local fmin `"`intform'"'
			if `"`custfmt_`v'_min'"' != "" local fmin `"`custfmt_`v'_min'"'
			local fx `"`intform'"'
			if `"`custfmt_`v'_max'"' != "" local fx `"`custfmt_`v'_max'"'
			local fn `"`intform'"'

			quietly putexcel A`r' = `"`vlab'"'
			forvalues k = 1/`K' {
				local x `v'`suf_`k''
				capture confirm variable `x', exact
				if _rc continue
				quietly summarize `x' if `touse' `cond_`k''
				if r(N) == 0 continue
				local nobs = r(N)
				scalar `sm' = r(mean)
				scalar `ss' = r(sd)
				scalar `smin' = r(min)
				scalar `smax' = r(max)
				quietly putexcel `col_`k'_0'`r' = (`sm'), nformat(`fm')
				if `nobs' > 1 quietly putexcel `col_`k'_1'`r' = (`ss'), nformat(`fs')
				quietly putexcel `col_`k'_2'`r' = (`smin'), nformat(`fmin')
				quietly putexcel `col_`k'_3'`r' = (`smax'), nformat(`fx')
			}
			* one-way ANOVA across the groups (equals the t test when there are two)
			if "`pvalue'" != "" {
				capture quietly oneway `v' `grp' if `touse'
				if !_rc & !missing(r(F)) {
					quietly putexcel `pcol'`r' = (Ftail(r(df_m), r(df_r), r(F))), nformat(`pf')
				}
			}
			local ++r
		}
		else {
			quietly putexcel A`r' = `"`vlab'"', bold
			* chi-square test of independence across the groups, on the variable's label row
			if "`pvalue'" != "" {
				capture quietly tabulate `v' `grp' if `touse', chi2
				if !_rc & !missing(r(p)) {
					quietly putexcel `pcol'`r' = (r(p)), nformat(`pf')
				}
			}
			local ++r

			* category levels: the union across blocks, so every block uses the same rows
			local levs
			local vl
			local isstr 0
			forvalues k = 1/`K' {
				local x `v'`suf_`k''
				capture confirm variable `x', exact
				if _rc continue
				capture confirm string variable `x', exact
				if !_rc local isstr 1
				quietly levelsof `x' if `touse' `cond_`k'', local(lk)
				local levs : list levs | lk
				if "`vl'" == "" local vl : value label `x'
			}
			if `isstr' local levs : list sort levs
			else if `"`levs'"' != "" {
				numlist "`levs'", sort
				local levs `r(numlist)'
			}

			foreach l of local levs {
				if `isstr' local llab `"`l'"'
				else if "`vl'" != "" local llab : label `vl' `l'
				else local llab "`l'"
				quietly putexcel A`r' = `"`llab'"'
				forvalues k = 1/`K' {
					local x `v'`suf_`k''
					capture confirm variable `x', exact
					if _rc continue
					quietly count if `touse' `cond_`k'' & !missing(`x')
					local den = r(N)
					if `den' == 0 continue
					if `isstr' quietly count if `touse' `cond_`k'' & `x' == `"`l'"'
					else quietly count if `touse' `cond_`k'' & `x' == `l'
					local nn = r(N)
					quietly putexcel `col_`k'_0'`r' = (100 * `nn' / `den'), nformat(`fp')
					quietly putexcel `col_`k'_1'`r' = (`nn'), nformat(`fn')
				}
				local ++r
			}
		}

		* ---- optional Missing row: % of the block's cases, and n ----
		if "`missing'" != "" {
			local fpm `"`decform'"%""'
			quietly putexcel A`r' = "Missing"
			forvalues k = 1/`K' {
				local x `v'`suf_`k''
				capture confirm variable `x', exact
				if _rc | `nbase_`k'' == 0 continue
				quietly count if `touse' `cond_`k'' & missing(`x')
				local nm = r(N)
				quietly putexcel `col_`k'_0'`r' = (100 * `nm' / `nbase_`k''), nformat(`fpm')
				quietly putexcel `col_`k'_1'`r' = (`nm'), nformat(`intform')
			}
			local ++r
		}
	}

	local lastdata = `r' - 1
	_descrtab_notes `r' `notes'
	local r = r(nextrow)

	di as txt `"file `using' saved (sheet `sheet', rows `row' to `lastdata', columns A to `lastcol')"'
	return scalar nextrow = `r'
	return local lastcol `lastcol'
end


* Writes each quoted note on its own row in column A, starting at row r.
cap program drop _descrtab_notes
program define _descrtab_notes, rclass
	gettoken r 0 : 0
	local rest : list retokenize 0
	while `"`rest'"' != "" {
		gettoken note rest : rest
		quietly putexcel A`r' = `"`note'"'
		local ++r
	}
	return scalar nextrow = `r'
end
