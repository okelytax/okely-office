using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OkelyOffice.Core.Excel
{
    public sealed class DefinedNameSpec
    {
        public string Name { get; set; }
        public string Category { get; set; }
        public string Description { get; set; }
        public string Formula { get; set; }
        public string[] Parameters { get; set; } = new string[0];
        public string[] Dependencies { get; set; } = new string[0];
        public bool IsSeparateTaxReview { get; set; }
    }

    /// <summary>
    /// Workbook-level defined-name catalogue for all 29 Add Names items (5 constants + 24 LAMBDA functions)
    /// plus the separate 30th Tax Review function (Okely_Tax_Analysis_SearchTerms).
    /// All LAMBDA parameters and LET variables avoid Excel A1 cell addresses and reserved R1C1 names (C, R).
    /// </summary>
    public static class DefinedNameCatalog
    {
        private static readonly HashSet<string> XlfnFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "LAMBDA", "LET", "MAP", "BYROW", "BYCOL", "MAKEARRAY", "REDUCE", "SCAN",
            "XLOOKUP", "XMATCH", "FILTER", "UNIQUE", "SORT", "SORTBY", "SEQUENCE",
            "VSTACK", "HSTACK", "TOCOL", "TOROW", "TEXTSPLIT", "TEXTJOIN", "CONCAT",
            "ISOMITTED", "IFNA", "SWITCH", "IFS", "CHOOSEROWS", "CHOOSECOLS",
            "TAKE", "DROP", "WRAPROWS", "WRAPCOLS", "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE",
            "FORECAST.ETS.CONFINT"
        };

        private static readonly List<DefinedNameSpec> AllSpecs = BuildCatalog();

        public static IReadOnlyList<DefinedNameSpec> PickerNames =>
            AllSpecs.Where(s => !s.IsSeparateTaxReview).ToList();

        public static DefinedNameSpec TaxReviewFunction =>
            AllSpecs.First(s => s.IsSeparateTaxReview);

        public static IReadOnlyList<DefinedNameSpec> AllIncludingTaxReview => AllSpecs;

        public static DefinedNameSpec FindByName(string name)
        {
            return AllSpecs.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        public static List<DefinedNameSpec> ResolveInstallOrder(IEnumerable<string> selectedNames)
        {
            var result = new List<DefinedNameSpec>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            void Visit(string name)
            {
                if (visited.Contains(name)) return;
                DefinedNameSpec spec = FindByName(name);
                if (spec == null) return;
                visited.Add(spec.Name);
                foreach (string dep in spec.Dependencies)
                {
                    Visit(dep);
                }
                result.Add(spec);
            }

            foreach (string name in selectedNames)
            {
                Visit(name);
            }
            return result;
        }

        public static List<string> FindSelectedDependents(string candidateName, IEnumerable<string> currentlySelected)
        {
            var selectedSet = new HashSet<string>(currentlySelected, StringComparer.OrdinalIgnoreCase);
            var dependents = new List<string>();
            foreach (string sel in selectedSet)
            {
                if (string.Equals(sel, candidateName, StringComparison.OrdinalIgnoreCase)) continue;
                var closure = ResolveInstallOrder(new[] { sel });
                if (closure.Any(s => string.Equals(s.Name, candidateName, StringComparison.OrdinalIgnoreCase)))
                {
                    dependents.Add(sel);
                }
            }
            return dependents;
        }

        /// <summary>
        /// Converts clean Excel 365 formula syntax into OOXML _xlfn./_xlpm. representation.
        /// </summary>
        public static string ToExcelComRefersTo(string cleanFormula)
        {
            if (string.IsNullOrWhiteSpace(cleanFormula)) return cleanFormula;
            if (!cleanFormula.StartsWith("=", StringComparison.Ordinal)) return cleanFormula;

            var lambdaParams = ExtractLambdaParameterNames(cleanFormula);
            var sb = new StringBuilder(cleanFormula.Length + 64);
            bool inQuotes = false;
            int i = 0;
            while (i < cleanFormula.Length)
            {
                char ch = cleanFormula[i];
                if (ch == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(ch);
                    i++;
                    continue;
                }
                if (!inQuotes && (char.IsLetter(ch) || ch == '_'))
                {
                    int start = i;
                    while (i < cleanFormula.Length && (char.IsLetterOrDigit(cleanFormula[i]) || cleanFormula[i] == '_' || cleanFormula[i] == '.'))
                    {
                        i++;
                    }
                    string ident = cleanFormula.Substring(start, i - start);
                    bool followedByParen = i < cleanFormula.Length && cleanFormula[i] == '(';

                    if (ident.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ||
                        ident.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase))
                    {
                        sb.Append(ident);
                    }
                    else if (followedByParen && XlfnFunctions.Contains(ident))
                    {
                        if (string.Equals(ident, "FILTER", StringComparison.OrdinalIgnoreCase))
                        {
                            sb.Append("_xlfn._xlws.FILTER");
                        }
                        else if (string.Equals(ident, "SORT", StringComparison.OrdinalIgnoreCase))
                        {
                            sb.Append("_xlfn._xlws.SORT");
                        }
                        else
                        {
                            sb.Append("_xlfn.").Append(ident);
                        }
                    }
                    else if (!followedByParen && lambdaParams.Contains(ident))
                    {
                        sb.Append("_xlpm.").Append(ident);
                    }
                    else
                    {
                        sb.Append(ident);
                    }
                    continue;
                }
                sb.Append(ch);
                i++;
            }
            return sb.ToString();
        }

        private static HashSet<string> ExtractLambdaParameterNames(string formula)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int searchFrom = 0;
            while (searchFrom < formula.Length)
            {
                int idx = formula.IndexOf("LAMBDA(", searchFrom, StringComparison.OrdinalIgnoreCase);
                if (idx < 0) break;
                int argsStart = idx + "LAMBDA(".Length;
                int depth = 1;
                bool inQuotes = false;
                var argRanges = new List<string>();
                var current = new StringBuilder();
                for (int i = argsStart; i < formula.Length && depth > 0; i++)
                {
                    char c = formula[i];
                    if (c == '"') { inQuotes = !inQuotes; current.Append(c); continue; }
                    if (!inQuotes)
                    {
                        if (c == '(') { depth++; current.Append(c); continue; }
                        if (c == ')')
                        {
                            depth--;
                            if (depth == 0)
                            {
                                argRanges.Add(current.ToString().Trim());
                                break;
                            }
                            current.Append(c);
                            continue;
                        }
                        if (c == ',' && depth == 1)
                        {
                            argRanges.Add(current.ToString().Trim());
                            current.Clear();
                            continue;
                        }
                    }
                    current.Append(c);
                }

                for (int a = 0; a < argRanges.Count - 1; a++)
                {
                    string p = argRanges[a].Trim('[', ']');
                    if (Regex.IsMatch(p, @"^[A-Za-z_][A-Za-z0-9_]*$"))
                    {
                        names.Add(p);
                    }
                }
                searchFrom = argsStart;
            }
            return names;
        }

        private static List<DefinedNameSpec> BuildCatalog()
        {
            return new List<DefinedNameSpec>
            {
                // -------------------------
                // Constants (5)
                // -------------------------
                new DefinedNameSpec { Name = "_HUNDREDS", Category = "Constants", Description = "Constant 100.", Formula = "=100" },
                new DefinedNameSpec { Name = "_THOUSANDS", Category = "Constants", Description = "Constant 1,000.", Formula = "=1000" },
                new DefinedNameSpec { Name = "_MILLIONS", Category = "Constants", Description = "Constant 1,000,000.", Formula = "=1000000" },
                new DefinedNameSpec { Name = "_BILLIONS", Category = "Constants", Description = "Constant 1,000,000,000.", Formula = "=1000000000" },
                new DefinedNameSpec { Name = "_BasisPoint", Category = "Constants", Description = "Basis-point multiplier 10,000 (0.01 = 100 bps).", Formula = "=10000" },

                // -------------------------
                // Arrays and text (6)
                // -------------------------
                new DefinedNameSpec
                {
                    Name = "Okely_Format_KeepBlank",
                    Category = "Arrays and text",
                    Description = "Preserve array shape, zeros, and errors; return empty text for true blanks.",
                    Parameters = new[] { "arr" },
                    Formula = "=LAMBDA(arr,MAP(arr,LAMBDA(val,IF(ISERROR(val),val,IF(ISBLANK(val),\"\",val)))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Format_RemoveBlankRowsCols",
                    Category = "Arrays and text",
                    Description = "Remove entirely blank/empty rows and columns while preserving zeros and errors.",
                    Parameters = new[] { "arr" },
                    Formula = "=LAMBDA(arr,LET(rkeep,BYROW(arr,LAMBDA(row_vec,SUM(--MAP(row_vec,LAMBDA(elem,IF(ISERROR(elem),1,IF(ISBLANK(elem),0,IF(elem=\"\",0,1))))))>0)),ckeep,BYCOL(arr,LAMBDA(col_vec,SUM(--MAP(col_vec,LAMBDA(elem,IF(ISERROR(elem),1,IF(ISBLANK(elem),0,IF(elem=\"\",0,1))))))>0)),IF(OR(SUM(--rkeep)=0,SUM(--ckeep)=0),\"\",FILTER(FILTER(arr,rkeep),ckeep))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_SearchContains",
                    Category = "Arrays and text",
                    Description = "Case-insensitive literal substring search in a 1D array (wildcards treated literally). Returns #N/A on miss.",
                    Parameters = new[] { "needle", "lookup_arr", "return_arr" },
                    Formula = "=LAMBDA(needle,lookup_arr,return_arr,IF(ISERROR(needle),needle,LET(nd,LOWER(needle),hits,MAP(lookup_arr,LAMBDA(item_val,IF(ISERROR(item_val),FALSE,ISNUMBER(FIND(nd,LOWER(item_val)))))),pos,XMATCH(TRUE,TOCOL(hits),0,1),IF(ISERROR(pos),NA(),IF(ROWS(lookup_arr)>=COLUMNS(lookup_arr),INDEX(return_arr,pos,0),INDEX(return_arr,0,pos))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_SuperXLOOKUP",
                    Category = "Arrays and text",
                    Description = "Orientation-aware lookup returning matching rows or columns with optional fallback, match mode, and search mode.",
                    Parameters = new[] { "lookup_val", "lookup_arr", "return_arr", "if_not_found", "match_mode", "search_mode" },
                    Formula = "=LAMBDA(lookup_val,lookup_arr,return_arr,[if_not_found],[match_mode],[search_mode],LET(nf,IF(ISOMITTED(if_not_found),NA(),if_not_found),mm,IF(ISOMITTED(match_mode),0,match_mode),sm,IF(ISOMITTED(search_mode),1,search_mode),is_vert,ROWS(lookup_arr)>=COLUMNS(lookup_arr),pos,XMATCH(lookup_val,lookup_arr,mm,sm),IF(ISNA(pos),nf,IF(ISERROR(pos),pos,IF(is_vert,INDEX(return_arr,pos,0),INDEX(return_arr,0,pos))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Format_CleanText",
                    Category = "Arrays and text",
                    Description = "Remove non-printing characters and non-breaking spaces and trim/collapse spaces.",
                    Parameters = new[] { "text_in" },
                    Formula = "=LAMBDA(text_in,MAP(text_in,LAMBDA(val,IF(ISERROR(val),val,IF(ISBLANK(val),\"\",TRIM(CLEAN(SUBSTITUTE(val,CHAR(160),\" \"))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Format_Initials",
                    Category = "Arrays and text",
                    Description = "Derive uppercase initials from a space-delimited name or array of names.",
                    Parameters = new[] { "name_in" },
                    Formula = "=LAMBDA(name_in,MAP(name_in,LAMBDA(val,IF(ISERROR(val),val,LET(txt,TRIM(CLEAN(SUBSTITUTE(val,CHAR(160),\" \"))),IF(txt=\"\",\"\",UPPER(CONCAT(LEFT(TEXTSPLIT(txt,\" \"),1)))))))))"
                },

                // -------------------------
                // Numeric and financial helpers (14)
                // -------------------------
                new DefinedNameSpec
                {
                    Name = "Okely_Percent_Change",
                    Category = "Numeric and financial",
                    Description = "Compute (current - prior) / ABS(prior). Equal inputs return 0; zero-base transitions return directional labels.",
                    Parameters = new[] { "curr_amt", "prior_amt" },
                    Formula = "=LAMBDA(curr_amt,prior_amt,IF(ISERROR(curr_amt),curr_amt,IF(ISERROR(prior_amt),prior_amt,IF(OR(ISTEXT(curr_amt),ISTEXT(prior_amt)),\"TEXT\",IF(curr_amt=prior_amt,0,IF(prior_amt=0,IF(curr_amt>0,\"Positive from Zero\",\"Negative from Zero\"),IF(curr_amt=0,IF(prior_amt>0,\"Zero from Positive\",\"Zero from Negative\"),(curr_amt-prior_amt)/ABS(prior_amt))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Check",
                    Category = "Numeric and financial",
                    Description = "Compare two amounts rounded via ROUND(x,-Precision). Returns TRUE if equal, else b-a; text in any argument returns TEXT.",
                    Parameters = new[] { "first_val", "second_val", "precision" },
                    Formula = "=LAMBDA(first_val,second_val,[precision],LET(prec,IF(ISOMITTED(precision),0,precision),IF(ISERROR(first_val),first_val,IF(ISERROR(second_val),second_val,IF(ISERROR(prec),prec,IF(OR(ISTEXT(first_val),ISTEXT(second_val),ISTEXT(prec)),\"TEXT\",IF(ROUND(first_val,-prec)=ROUND(second_val,-prec),TRUE,second_val-first_val)))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Forecast_DepartsFromETS",
                    Category = "Numeric and financial",
                    Description = "Return TRUE when ROUND(ABS(TargetAmount-ComparisonAmount),-Precision) exceeds rounded ETS confidence interval; #N/A on error.",
                    Parameters = new[] { "TargetYear", "TargetAmount", "ComparisonAmount", "AmountsExceptLastYear", "YearsExceptLast", "Precision" },
                    Formula = "=LAMBDA(TargetYear,TargetAmount,ComparisonAmount,AmountsExceptLastYear,YearsExceptLast,[Precision],IF(OR(ISTEXT(TargetYear),ISTEXT(TargetAmount),ISTEXT(ComparisonAmount),IF(ISOMITTED(Precision),FALSE,ISTEXT(Precision))),\"TEXT\",IFERROR(LET(prec,IF(ISOMITTED(Precision),0,Precision),band,FORECAST.ETS.CONFINT(TargetYear,AmountsExceptLastYear,YearsExceptLast),variance,ABS(TargetAmount-ComparisonAmount),ROUND(variance,-prec)>ROUND(ABS(band),-prec)),NA())))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Forecast_WithinETSCI",
                    Category = "Numeric and financial",
                    Description = "Return TRUE when ROUND(ABS(TargetAmount-ComparisonAmount),-Precision) is <= rounded ETS confidence interval; #N/A on error.",
                    Parameters = new[] { "TargetYear", "TargetAmount", "ComparisonAmount", "AmountsExceptLastYear", "YearsExceptLast", "Precision" },
                    Formula = "=LAMBDA(TargetYear,TargetAmount,ComparisonAmount,AmountsExceptLastYear,YearsExceptLast,[Precision],IF(OR(ISTEXT(TargetYear),ISTEXT(TargetAmount),ISTEXT(ComparisonAmount),IF(ISOMITTED(Precision),FALSE,ISTEXT(Precision))),\"TEXT\",IFERROR(LET(prec,IF(ISOMITTED(Precision),0,Precision),band,FORECAST.ETS.CONFINT(TargetYear,AmountsExceptLastYear,YearsExceptLast),variance,ABS(TargetAmount-ComparisonAmount),ROUND(variance,-prec)<=ROUND(ABS(band),-prec)),NA())))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Finance_MarginOnSellingPrice",
                    Category = "Numeric and financial",
                    Description = "(ABS(selling_price) - ABS(cost)) / ABS(selling_price); returns #N/A on zero denominator.",
                    Parameters = new[] { "selling_price", "cost" },
                    Formula = "=LAMBDA(selling_price,cost,IF(ISERROR(selling_price),selling_price,IF(ISERROR(cost),cost,IF(ABS(selling_price)=0,NA(),(ABS(selling_price)-ABS(cost))/ABS(selling_price)))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Finance_MarkupOnCost",
                    Category = "Numeric and financial",
                    Description = "(ABS(selling_price) - ABS(cost)) / ABS(cost); returns #N/A on zero denominator.",
                    Parameters = new[] { "selling_price", "cost" },
                    Formula = "=LAMBDA(selling_price,cost,IF(ISERROR(selling_price),selling_price,IF(ISERROR(cost),cost,IF(ABS(cost)=0,NA(),(ABS(selling_price)-ABS(cost))/ABS(cost)))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_SafeDivide",
                    Category = "Numeric and financial",
                    Description = "Divide numerator by denominator; return fallback (default empty string) on division error while preserving input errors.",
                    Parameters = new[] { "num", "den", "fallback" },
                    Formula = "=LAMBDA(num,den,[fallback],LET(fb,IF(ISOMITTED(fallback),\"\",fallback),IF(ISERROR(num),num,IF(ISERROR(den),den,IF(den=0,fb,IFERROR(num/den,fb))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Percent_Increase_Decrease",
                    Category = "Numeric and financial",
                    Description = "Apply a percentage increase followed by a percentage decrease (omitted rates default to 0).",
                    Parameters = new[] { "amt", "inc_rate", "dec_rate" },
                    Formula = "=LAMBDA(amt,[inc_rate],[dec_rate],LET(ir,IF(ISOMITTED(inc_rate),0,inc_rate),dr,IF(ISOMITTED(dec_rate),0,dec_rate),amt*(1+ir)*(1-dr)))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Percent_Increase_Decrease_Reverse",
                    Category = "Numeric and financial",
                    Description = "Recover original amount before percentage increase/decrease. Undefined factor returns #N/A.",
                    Parameters = new[] { "final_amt", "inc_rate", "dec_rate" },
                    Formula = "=LAMBDA(final_amt,[inc_rate],[dec_rate],LET(ir,IF(ISOMITTED(inc_rate),0,inc_rate),dr,IF(ISOMITTED(dec_rate),0,dec_rate),fac,(1+ir)*(1-dr),IF(fac=0,NA(),final_amt/fac)))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Rolling_Average",
                    Category = "Numeric and financial",
                    Description = "Trailing rolling average of window length n; earlier positions blank; row output for multi-column input.",
                    Parameters = new[] { "vals", "win" },
                    Formula = "=LAMBDA(vals,win,LET(is_row,COLUMNS(vals)>ROWS(vals),vec,IF(is_row,TOROW(vals),TOCOL(vals)),cnt,IF(is_row,COLUMNS(vec),ROWS(vec)),idx,SEQUENCE(IF(is_row,1,cnt),IF(is_row,cnt,1)),MAP(idx,LAMBDA(pos,IF(OR(win<=0,pos<win),\"\",AVERAGE(IF(is_row,CHOOSECOLS(vec,SEQUENCE(1,win,pos-win+1)),CHOOSEROWS(vec,SEQUENCE(win,1,pos-win+1)))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Rolling_Sum",
                    Category = "Numeric and financial",
                    Description = "Trailing rolling sum of window length n; earlier positions blank; row output for multi-column input.",
                    Parameters = new[] { "vals", "win" },
                    Formula = "=LAMBDA(vals,win,LET(is_row,COLUMNS(vals)>ROWS(vals),vec,IF(is_row,TOROW(vals),TOCOL(vals)),cnt,IF(is_row,COLUMNS(vec),ROWS(vec)),idx,SEQUENCE(IF(is_row,1,cnt),IF(is_row,cnt,1)),MAP(idx,LAMBDA(pos,IF(OR(win<=0,pos<win),\"\",SUM(IF(is_row,CHOOSECOLS(vec,SEQUENCE(1,win,pos-win+1)),CHOOSEROWS(vec,SEQUENCE(win,1,pos-win+1)))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_ETR",
                    Category = "Numeric and financial",
                    Description = "Effective tax rate: tax / PBT for positive PBT; #N/A for 0 PBT; loss label for negative PBT; flags text inputs.",
                    Parameters = new[] { "tax_exp", "pbt", "loss_label" },
                    Formula = "=LAMBDA(tax_exp,pbt,[loss_label],LET(lbl,IF(ISOMITTED(loss_label),\"Loss / negative PBT\",loss_label),IF(ISERROR(tax_exp),tax_exp,IF(ISERROR(pbt),pbt,IF(OR(ISTEXT(tax_exp),ISTEXT(pbt)),\"TEXT\",IF(pbt=0,NA(),IF(pbt<0,lbl,tax_exp/pbt)))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Tax_Amount",
                    Category = "Numeric and financial",
                    Description = "Extract included tax element from gross amount using supplied rate (gross * rate / (1 + rate)).",
                    Parameters = new[] { "gross", "rate" },
                    Formula = "=LAMBDA(gross,rate,IF(ISERROR(gross),gross,IF(ISERROR(rate),rate,IF(OR(ISTEXT(gross),ISTEXT(rate)),\"TEXT\",IF(1+rate=0,NA(),gross*rate/(1+rate))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Tax_Effect",
                    Category = "Numeric and financial",
                    Description = "Multiply amount by supplied tax rate and round to optional decimals (default 0); flags text inputs.",
                    Parameters = new[] { "amt", "rate", "decimals" },
                    Formula = "=LAMBDA(amt,rate,[decimals],LET(dec,IF(ISOMITTED(decimals),0,decimals),IF(ISERROR(amt),amt,IF(ISERROR(rate),rate,IF(OR(ISTEXT(amt),ISTEXT(rate)),\"TEXT\",ROUND(amt*rate,dec))))))"
                },

                // -------------------------
                // Materiality and movement (4)
                // -------------------------
                new DefinedNameSpec
                {
                    Name = "Okely_TestThreshold",
                    Category = "Materiality and movement",
                    Description = "Evaluate materiality thresholds across CY/PY/EITHER/DIFF/ALL bases and AMOUNT/PERCENT/ANY/BOTH modes (defaults DIFF/ANY; unknown falls back to DIFF/ANY).",
                    Parameters = new[] { "curr_amt", "prior_amt", "abs_t", "pct_t", "basis", "mode" },
                    Formula = "=LAMBDA(curr_amt,prior_amt,[abs_t],[pct_t],[basis],[mode],LET(at_in,IF(ISOMITTED(abs_t),0,IF(ISBLANK(abs_t),0,abs_t)),pt_in,IF(ISOMITTED(pct_t),0,IF(ISBLANK(pct_t),0,pct_t)),IF(ISERROR(curr_amt),curr_amt,IF(ISERROR(prior_amt),prior_amt,IF(ISERROR(at_in),at_in,IF(ISERROR(pt_in),pt_in,IF(OR(ISTEXT(curr_amt),ISTEXT(prior_amt),ISTEXT(at_in),ISTEXT(pt_in)),\"TEXT\",LET(cv,N(curr_amt),pv,N(prior_amt),dv,ABS(cv-pv),at,ABS(N(at_in)),pt,ABS(N(pt_in)),ab_on,at>0,pc_on,pt>0,bs,UPPER(TRIM(IF(ISOMITTED(basis),\"DIFF\",IF(basis=\"\",\"DIFF\",basis)))),md,UPPER(TRIM(IF(ISOMITTED(mode),\"ANY\",IF(mode=\"\",\"ANY\",mode)))),bval,SWITCH(bs,\"CY\",ABS(cv),\"PY\",ABS(pv),\"EITHER\",MAX(ABS(cv),ABS(pv)),\"ALL\",MAX(ABS(cv),ABS(pv),dv),dv),amt_hit,IF(ab_on,bval>=at,FALSE),pct_indet,AND(pv=0,cv<>0),pct_hit,IF(NOT(pc_on),FALSE,IF(AND(pv=0,cv=0),FALSE,IF(pct_indet,NA(),(dv/ABS(pv))>=pt))),SWITCH(md,\"AMOUNT\",IF(NOT(ab_on),\"NO THRESHOLD\",amt_hit),\"PERCENT\",IF(NOT(pc_on),\"NO THRESHOLD\",IF(pct_indet,NA(),pct_hit)),\"BOTH\",IF(OR(NOT(ab_on),NOT(pc_on)),\"NO THRESHOLD\",IF(NOT(amt_hit),FALSE,IF(pct_indet,NA(),pct_hit))),IF(AND(NOT(ab_on),NOT(pc_on)),\"NO THRESHOLD\",IF(AND(ab_on,amt_hit),TRUE,IF(AND(pc_on,pct_indet),NA(),IF(AND(pc_on,pct_hit),TRUE,FALSE)))))))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_SignificantMovement",
                    Category = "Materiality and movement",
                    Description = "Return Significant, Not significant, Review: from zero, No materiality, or TEXT. Equal CY and PY returns Not significant.",
                    Parameters = new[] { "curr_amt", "prior_amt", "abs_t", "pct_t", "basis", "mode" },
                    Dependencies = new[] { "Okely_TestThreshold" },
                    Formula = "=LAMBDA(curr_amt,prior_amt,[abs_t],[pct_t],[basis],[mode],LET(at,IF(ISOMITTED(abs_t),0,abs_t),pt,IF(ISOMITTED(pct_t),0,pct_t),bs,IF(ISOMITTED(basis),\"DIFF\",basis),md,IF(ISOMITTED(mode),\"ANY\",mode),res,Okely_TestThreshold(curr_amt,prior_amt,at,pt,bs,md),IF(ISNA(res),\"Review: from zero\",IF(ISERROR(res),res,IF(res=\"NO THRESHOLD\",\"No materiality\",IF(ISTEXT(res),res,IF(AND(res,curr_amt<>prior_amt),\"Significant\",\"Not significant\")))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Narrative_Movement",
                    Category = "Materiality and movement",
                    Description = "Readable CY/PY movement narrative with label, materiality prefix, unchanged/from-zero phrasing, absolute change, and % change.",
                    Parameters = new[] { "item_label", "curr_amt", "prior_amt", "abs_t", "pct_t", "basis", "mode" },
                    Dependencies = new[] { "Okely_TestThreshold", "Okely_Percent_Change" },
                    Formula = "=LAMBDA(item_label,curr_amt,prior_amt,[abs_t],[pct_t],[basis],[mode],LET(at,IF(ISOMITTED(abs_t),0,abs_t),pt,IF(ISOMITTED(pct_t),0,pct_t),bs,IF(ISOMITTED(basis),\"DIFF\",basis),md,IF(ISOMITTED(mode),\"ANY\",mode),res,Okely_TestThreshold(curr_amt,prior_amt,at,pt,bs,md),IF(IFERROR(res=\"TEXT\",FALSE),\"TEXT\",IF(AND(ISERROR(res),NOT(ISNA(res))),res,LET(lbl,IF(TRIM(item_label&\"\")=\"\",\"Amount\",TRIM(item_label&\"\")),cv,N(curr_amt),pv,N(prior_amt),chg,cv-pv,pct,Okely_Percent_Change(cv,pv),pfx,IF(ISNA(res),\"Review: from zero. \",IF(res=\"NO THRESHOLD\",\"\",IF(res,\"Material: \",\"Immaterial: \"))),IF(cv=pv,pfx&lbl&\" was unchanged at \"&TEXT(cv,\"#,##0.0\"),IF(pv=0,pfx&lbl&IF(cv>0,\" increased from zero to \",\" decreased from zero to \")&TEXT(cv,\"#,##0.0\"),pfx&lbl&IF(chg>0,\" increased by \",\" decreased by \")&TEXT(ABS(chg),\"#,##0.0\")&IF(ISNUMBER(pct),\" (\"&TEXT(ABS(pct),\"0.0%\")&\")\",\"\"))))))))"
                },
                new DefinedNameSpec
                {
                    Name = "Okely_Narrative_Analysis",
                    Category = "Materiality and movement",
                    Description = "Defaults to ALL/ANY; returns Okely_Percent_Change when material, else Immaterial, Review: from zero, No materiality, or TEXT.",
                    Parameters = new[] { "curr_amt", "prior_amt", "abs_t", "pct_t", "basis", "mode" },
                    Dependencies = new[] { "Okely_TestThreshold", "Okely_Percent_Change" },
                    Formula = "=LAMBDA(curr_amt,prior_amt,[abs_t],[pct_t],[basis],[mode],LET(at,IF(ISOMITTED(abs_t),0,abs_t),pt,IF(ISOMITTED(pct_t),0,pct_t),bs,IF(ISOMITTED(basis),\"ALL\",basis),md,IF(ISOMITTED(mode),\"ANY\",mode),res,Okely_TestThreshold(curr_amt,prior_amt,at,pt,bs,md),IF(ISNA(res),\"Review: from zero\",IF(ISERROR(res),res,IF(res=\"NO THRESHOLD\",\"No materiality\",IF(res=\"TEXT\",\"TEXT\",IF(res,Okely_Percent_Change(curr_amt,prior_amt),\"Immaterial\")))))))"
                },

                // -------------------------
                // Separate Tax Review function (30th — excluded from 29-name picker)
                // -------------------------
                new DefinedNameSpec
                {
                    Name = "Okely_Tax_Analysis_SearchTerms",
                    Category = "Tax Review",
                    Description = "Case-insensitive regex review against tbl_Okely_Tax_Analysis_SearchTerms combined with materiality finding.",
                    Parameters = new[] { "desc_a", "desc_b", "desc_c", "curr_amt", "prior_amt", "abs_t", "pct_t", "basis", "mode" },
                    Dependencies = new[] { "Okely_TestThreshold" },
                    IsSeparateTaxReview = true,
                    Formula = "=LAMBDA(desc_a,[desc_b],[desc_c],[curr_amt],[prior_amt],[abs_t],[pct_t],[basis],[mode],LET(da,IF(ISERROR(desc_a),\"\",TRIM(desc_a&\"\")),db,IF(ISOMITTED(desc_b),\"\",IF(ISERROR(desc_b),\"\",TRIM(desc_b&\"\"))),dc,IF(ISOMITTED(desc_c),\"\",IF(ISERROR(desc_c),\"\",TRIM(desc_c&\"\"))),has_cy,NOT(ISOMITTED(curr_amt)),has_py,NOT(ISOMITTED(prior_amt)),at,IF(ISOMITTED(abs_t),0,abs_t),pt,IF(ISOMITTED(pct_t),0,pct_t),bs,IF(ISOMITTED(basis),\"EITHER\",IF(basis=\"\",\"EITHER\",basis)),md,IF(ISOMITTED(mode),\"ANY\",IF(mode=\"\",\"ANY\",mode)),full_desc,TRIM(da&\" \"&db&\" \"&dc),match_txt,IF(OR(ISERROR(desc_a),IF(ISOMITTED(desc_b),FALSE,ISERROR(desc_b)),IF(ISOMITTED(desc_c),FALSE,ISERROR(desc_c)),full_desc=\"\"),\"Incomplete description\",LET(roots,CHOOSECOLS(tbl_Okely_Tax_Analysis_SearchTerms[#Data],2),pats,CHOOSECOLS(tbl_Okely_Tax_Analysis_SearchTerms[#Data],3),hits,MAP(roots,pats,LAMBDA(rt,pat,IF(TRIM(pat&\"\")=\"\",\"\",LET(ok,IFERROR(REGEXTEST(full_desc,pat,1),\"#PATTERN\"),IF(ok=\"#PATTERN\",\"Invalid pattern: \"&pat,IF(ok,TRIM(rt&\"\"),\"\")))))),nonempty,FILTER(hits,hits<>\"\",\"\"),IF(INDEX(nonempty,1)=\"\",\"OK\",\"[\"&TEXTJOIN(\", \",TRUE,UNIQUE(nonempty))&\"]\"))),cy_bad,IF(has_cy,OR(ISERROR(curr_amt),ISTEXT(curr_amt)),FALSE),py_bad,IF(has_py,OR(ISERROR(prior_amt),ISTEXT(prior_amt)),FALSE),mov_txt,IF(OR(cy_bad,py_bad),\"Unusable amount input\",IF(AND(NOT(has_cy),NOT(has_py)),\"\",LET(cv,IF(has_cy,N(curr_amt),0),pv,IF(has_py,N(prior_amt),0),chg,cv-pv,res,Okely_TestThreshold(cv,pv,at,pt,bs,md),detail,\"CY \"&TEXT(cv,\"#,##0.00\")&\", PY \"&TEXT(pv,\"#,##0.00\")&\", Change \"&TEXT(chg,\"+#,##0.00;-#,##0.00;0.00\"),IF(ISNA(res),\"Review: from zero (\"&detail&\")\",IF(res=\"NO THRESHOLD\",\"Review (\"&detail&\")\",IF(ISERROR(res),\"Invalid option\",IF(res,detail,\"Immaterial\"))))))),IF(ISERROR(bs),\"Invalid AmountBasis\",IF(ISERROR(md),\"Invalid ThresholdBasis\",IF(NOT(OR(bs=\"CY\",bs=\"PY\",bs=\"EITHER\",bs=\"DIFF\",bs=\"ALL\")),\"Invalid AmountBasis: use CY, PY, EITHER, DIFF, or ALL\",IF(NOT(OR(md=\"ANY\",md=\"AMOUNT\",md=\"PERCENT\",md=\"BOTH\")),\"Invalid ThresholdBasis: use ANY, AMOUNT, PERCENT, or BOTH\",IF(mov_txt=\"\",match_txt,match_txt&\" | \"&mov_txt)))))))"
                }
            };
        }
    }
}
