using System.Collections.Generic;

namespace OkelyOffice.Core.Excel
{
    public sealed class TaxReviewRuleRow
    {
        public string Category { get; set; }
        public string SearchRoot { get; set; }
        public string RegexPattern { get; set; }
        public string Reason { get; set; }
    }

    /// <summary>
    /// Editable 63-row Australian tax review regular-expression catalogue seeded into the Okely_Tax_Analysis worksheet.
    /// Outputs act strictly as review flags for practitioner judgement, not automatic tax adjustments.
    /// </summary>
    public static class TaxReviewCatalog
    {
        public static readonly IReadOnlyList<TaxReviewRuleRow> DefaultRows = new List<TaxReviewRuleRow>
        {
            // Assets (14)
            Row("Assets", "Depreciation", @"\bdepreciat\w*\b", "Flags accounting depreciation wording for Division 40 / capital allowance reconciliation."),
            Row("Assets", "Disposal", @"\bdispos(?:al|als|e|ed|ing)?\b", "Flags asset disposal wording for balancing adjustment or CGT review."),
            Row("Assets", "Expense", @"\bexpens\w*\b", "Flags items described as expensed for capital-versus-revenue review."),
            Row("Assets", "Gain on sale", @"\bgains?\s+(?:arising\s+)?on\s+(?:the\s+)?sale\b", "Flags accounting gains on sale requiring tax profit/CGT adjustment."),
            Row("Assets", "Gain on disposal", @"\bgains?\s+(?:arising\s+)?on\s+(?:the\s+)?dispos(?:al|e)\b", "Flags accounting gains on disposal requiring tax balancing adjustment review."),
            Row("Assets", "Loss on disposal", @"\bloss(?:es)?\s+(?:arising\s+)?on\s+(?:the\s+)?dispos(?:al|e)\b", "Flags accounting losses on disposal requiring tax balancing adjustment or capital loss review."),
            Row("Assets", "Loss on sale", @"\bloss(?:es)?\s+(?:arising\s+)?on\s+(?:the\s+)?sale\b", "Flags accounting losses on sale requiring CGT or balancing adjustment review."),
            Row("Assets", "Transfer", @"\btransfer\w*\b", "Flags asset or balance transfers for rollover, consolidation, or market-value review."),
            Row("Assets", "Revaluation", @"\brevalu\w*\b", "Flags fair-value or asset revaluation movements that are generally non-assessable/non-deductible."),
            Row("Assets", "Acquisition", @"\b(?:acqui(?:re|red|ring|sition|sitions)|takeover\w*)\b", "Flags acquisition or takeover descriptions for cost-base and capital expenditure review."),
            Row("Assets", "Improvement", @"\bimprov(?:e|es|ed|ing|ement|ements)\b", "Flags asset improvement wording to distinguish capital improvements from deductible repairs."),
            Row("Assets", "Replacement", @"\breplac\w*\b", "Flags replacement wording to test whether an entire asset was replaced on capital account."),
            Row("Assets", "Initial repairs", @"\binitial[-\s]+repairs?\b", "Flags initial repairs on acquired assets, which are generally capital in nature."),
            Row("Assets", "Write down", @"\b(?:(?:write|writes|writing|written)[-\s]*down|write[-\s]*downs?)\b", "Flags asset write-downs for impairment timing and tax-base review."),

            // Capital (14)
            Row("Capital", "Maintenance", @"\bmaint(?:ain|ained|aining|enance)\w*\b", "Flags maintenance descriptions to confirm revenue deductibility versus capital improvement."),
            Row("Capital", "Repair", @"\brepair\w*\b", "Flags repair descriptions to verify ordinary repair versus capital replacement or initial repair."),
            Row("Capital", "Litigation", @"\b(?:litigat\w*|legal[-\s]+claim\w*|court[-\s]+claim\w*)\b", "Flags litigation or legal claim costs to test capital-versus-revenue character."),
            Row("Capital", "Restructure", @"\b(?:restructur\w*|reorganis\w*|reorganiz\w*|reorganisation\w*|reorganization\w*)\b", "Flags corporate restructure or reorganisation costs for section 40-880 / capital review."),
            Row("Capital", "Transaction costs", @"\btransaction[-\s]+costs?\b", "Flags transaction costs associated with acquisitions, disposals, or financing."),
            Row("Capital", "Establishment costs", @"\b(?:establish\w*|formation)[-\s]+(?:costs?|expenses?|fees?)\b", "Flags business or entity establishment costs for capital / section 40-880 review."),
            Row("Capital", "Consulting", @"\bconsult(?:ant|ants|ancy|ancies|ing)?\b", "Flags consulting expenditure for project capital-versus-revenue analysis."),
            Row("Capital", "Professional fees", @"\bprofessional[-\s]+fees?\b", "Flags professional fees to review underlying capital or business-structure purpose."),
            Row("Capital", "Advisory fees", @"\badvis(?:ory|er|ers|or|ors)[-\s]+fees?\b", "Flags adviser/advisory fees for capital transaction or structuring review."),
            Row("Capital", "Legal fees", @"\blegal[-\s]+(?:fees?|costs?|expenses?)\b", "Flags legal expenditure to assess revenue versus capital or non-deductible character."),
            Row("Capital", "Due diligence", @"\bdue[-\s]+diligence\b", "Flags due diligence costs for acquisition cost-base or blackhole expenditure review."),
            Row("Capital", "Valuation fees", @"\bvaluat\w*[-\s]+(?:fees?|costs?|expenses?)\b", "Flags valuation fees to confirm purpose (tax compliance, capital transaction, or asset valuation)."),
            Row("Capital", "Goodwill", @"\bgood[-\s]*will\b", "Flags goodwill entries, which are generally non-depreciable capital assets."),
            Row("Capital", "Capital", @"\b(?:capital(?:ised|ized|isation|ization)?|capex)\b", "Flags capitalised expenditure or capex references requiring tax capital treatment check."),

            // Deductibility (11)
            Row("Deductibility", "Amortisation", @"\bamorti[sz]\w*\b", "Flags accounting amortisation for add-back and intangible/borrowing-cost tax treatment."),
            Row("Deductibility", "Entertain", @"\bentertain\w*\b", "Flags entertainment expenditure for Division 32 non-deductibility and FBT reconciliation."),
            Row("Deductibility", "Fringe Benefit", @"\b(?:fringe\s*benefit\w*|FBT)\b", "Flags fringe benefits and FBT items for timing and gross-up deductibility checks."),
            Row("Deductibility", "Impairment", @"\bimpair\w*\b", "Flags accounting impairment losses that are generally non-deductible until realised."),
            Row("Deductibility", "Meal", @"\bmeal(?:s|ing)?\b", "Flags meal expenses to review entertainment rules versus deductible travel/sustenance."),
            Row("Deductibility", "Interest", @"\binterest(?:\s+(?:expense|income|outlay|costs?))?\b", "Flags interest items for thin capitalisation, debt-deduction, and withholding review."),
            Row("Deductibility", "Withholding tax", @"\b(?:withholding[-\s]+tax|WHT)\b", "Flags withholding tax items to check deductibility, gross-up clauses, and remittance compliance."),
            Row("Deductibility", "Recoupment", @"\brecoup\w*\b", "Flags recoupments for Subdivision 20-A assessable recoupment review."),
            Row("Deductibility", "Reimbursement", @"\breimburs\w*\b", "Flags reimbursements for assessability or expense-offset treatment."),
            Row("Deductibility", "Donations", @"\bdonat\w*\b", "Flags donations to confirm DGR status and Division 30 deductibility limits."),
            Row("Deductibility", "Immaterial", @"\b(?:im)?material\w*\b", "Flags materiality notes or adjustments requiring explicit tax verification."),

            // Incurred (1)
            Row("Incurred", "Entirety", @"\bentiret(?:y|ies)\b", "Flags references to an entirety for capital-replacement and incurred-timing review."),

            // Lease (7)
            Row("Lease", "Lease", @"\b(?:leas(?:e|es|ed|ing|er|ers)|less(?:ee|ees|or|ors))\b", "Flags lease wording for AASB 16 accounting-to-tax rental deduction adjustments."),
            Row("Lease", "Right of Use", @"\b(?:right[-\s]+of[-\s]+use|ROU)\b", "Flags right-of-use asset entries that must be reversed for tax purposes."),
            Row("Lease", "AASB 16", @"\bAASB[-\s]*16\b", "Flags explicit AASB 16 lease accounting entries requiring tax add-back and rent deduction."),
            Row("Lease", "Lease liability", @"\blease[-\s]+liabilit(?:y|ies)\b", "Flags lease liability balances and interest accretion for AASB 16 tax reconciliation."),
            Row("Lease", "Lease payment", @"\b(?:lease[-\s]+payments?|rental[-\s]+payments?)\b", "Flags lease or rental payments to confirm deductible contractual rent paid/incurred."),
            Row("Lease", "Lease termination", @"\b(?:lease[-\s]+terminat\w*|terminat\w*[-\s]+lease)\b", "Flags lease termination or surrender payments for capital versus revenue review."),
            Row("Lease", "Hire purchase", @"\b(?:hire[-\s]*purchase|HP[-\s]+agreement)\b", "Flags hire-purchase arrangements for Division 240 notional sale and loan treatment."),

            // Timing (16)
            Row("Timing", "Accrual", @"\b(?:accru\w*|unbilled)\b", "Flags accruals and unbilled balances to test whether liabilities are presently incurred under s 8-1."),
            Row("Timing", "Provision", @"\bprov\w*\b", "Flags accounting provisions (leave, warranty, make-good, etc.) that are generally non-deductible until paid/incurred."),
            Row("Timing", "Write off", @"\b(?:(?:write|writes|writing|written)[-\s]*off|write[-\s]*offs?)\b", "Flags write-offs to verify actual physical write-off criteria for tax deductibility."),
            Row("Timing", "Write up", @"\b(?:(?:write|writes|writing|written)[-\s]*up|write[-\s]*ups?)\b", "Flags upward balance adjustments for assessability and timing review."),
            Row("Timing", "FX", @"\bFX\b", "Flags standalone FX entries for Division 775 / TOFA realised-versus-unrealised review."),
            Row("Timing", "Forex", @"\bforex\b", "Flags forex entries for Division 775 / TOFA realised-versus-unrealised review."),
            Row("Timing", "Foreign exchange", @"\bforeign[-\s]+exchange\b", "Flags foreign exchange movements for realised/unrealised tax timing adjustments."),
            Row("Timing", "Unrealised", @"\bunreali[sz]\w*\b", "Flags unrealised gains or losses that are generally excluded unless a fair-value/TOFA election applies."),
            Row("Timing", "Realised", @"\breali[sz]\w*\b", "Flags realised gains or losses to confirm recognition in the correct income year."),
            Row("Timing", "Retranslation", @"\bretranslat\w*\b", "Flags currency retranslation adjustments for Division 775 / functional currency review."),
            Row("Timing", "TOFA", @"\b(?:TOFA|taxation[-\s]+of[-\s]+financial[-\s]+arrangements?|financial[-\s]+arrangements?)\b", "Flags Division 230 TOFA financial arrangement timing and election checks."),
            Row("Timing", "Bonus", @"\b(?:bonus(?:es)?|incentive[-\s]+payments?|performance[-\s]+payments?)\b", "Flags bonus and incentive accruals to test definitive commitment at year-end."),
            Row("Timing", "Bad debt", @"\bbad[-\s]+debts?\b", "Flags bad debts to verify s 25-35 actual write-off before year-end and prior inclusion in assessable income."),
            Row("Timing", "Doubtful debt", @"\bdoubtful[-\s]+debts?\b", "Flags doubtful debt provisions, which are generally non-deductible for tax."),
            Row("Timing", "Prepayment", @"\bpre[-\s]*pay\w*\b", "Flags prepayments for Subdivision H apportionment over the eligible service period."),
            Row("Timing", "Blackhole expenditure / Business Related costs", @"\b(?:black[-\s]*hole|business[-\s]+related[-\s]+costs?|BRC)\b", "Flags business-related capital costs eligible for 5-year s 40-880 deduction.")
        };

        private static TaxReviewRuleRow Row(string category, string root, string regex, string reason)
        {
            return new TaxReviewRuleRow
            {
                Category = category,
                SearchRoot = root,
                RegexPattern = regex,
                Reason = reason
            };
        }
    }
}
