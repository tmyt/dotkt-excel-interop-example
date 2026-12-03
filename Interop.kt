import kotlin.contracts.ExperimentalContracts
import kotlin.contracts.contract
import Microsoft.Office.Interop.Excel.ApplicationClass
import Microsoft.Office.Interop.Excel.Range
import Microsoft.Office.Interop.Excel.Workbook
import Microsoft.Office.Interop.Excel.Worksheet

@OptIn(ExperimentalContracts::class)
inline fun <R> ApplicationClass.use(block: ApplicationClass.() -> R): R {
    contract {
        callsInPlace(block, kotlin.contracts.InvocationKind.EXACTLY_ONCE)
    }
    try {
        return block(this)
    } finally {
        this.Quit()
    }
}

@OptIn(ExperimentalContracts::class)
inline fun <R> Workbook.use(block: Workbook.() -> R): R {
    contract {
        callsInPlace(block, kotlin.contracts.InvocationKind.EXACTLY_ONCE)
    }
    try {
        return block(this)
    } finally {
        this.Close(false, System.Type.Missing, System.Type.Missing)
    }
}

fun Worksheet.evaluateRange(formula: String): Range {
    return this.Evaluate(formula) as Range
}