# CallFromExcel.jl - call Julia from Excel

Call [Julia](https://julialang.org/) from Microsoft Excel worksheets and from VBA. The code, issues and releases are on [GitHub](https://github.com/PGS62/CallFromExcel.jl).

CallFromExcel is an Excel add-in that lets you use any Julia function in a worksheet formula. For example, `=JuliaEval("using LinearAlgebra")` makes the functions of one of Julia's standard libraries available, then `=JuliaCall("eigvals", A1:J10)` passes a range to Julia as a matrix and returns its eigenvalues to the worksheet (as complex numbers, if the matrix isn't symmetric) - something Excel has no built-in function for. Keep your front end in Excel, and do the heavy computation in Julia.

 * Your own Julia functions can also be worksheet functions in their own right: mark one with `@excel` and call it as `=jl.my_function(A1, B1)` - see [Your own worksheet functions](own_functions.md).
 * Keep large or complex Julia objects - a big matrix, a fitted model, a DataFrame - in Julia, and pass them between formulas as [handles](handles.md): short strings such as `jl:Array#17@k3x9` that stand for the objects.
 * A Julia tab on Excel's ribbon starts Julia and loads your Julia files.
 * Compatible with Excel's [dynamic array formulas](https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531).
 * Supports 64-bit Excel for Windows (not Mac, not 32-bit Excel). For LibreOffice Calc, see Tim Gebbels' [CallFromCalc](https://github.com/TimG1964/CallFromCalc.jl).
 * Run Julia under either Windows or Linux (via [WSL](https://docs.microsoft.com/en-us/windows/wsl/about)).
 * Installation doesn't need admin rights.
 * CallFromExcel is the successor to [JuliaExcel](https://github.com/PGS62/JuliaExcel.jl), with its Excel add-in rewritten from VBA to C# for speed. See [Upgrading from JuliaExcel](@ref upgrading-from-juliaexcel).

## Demo
Here's a quick demonstration of CallFromExcel's functions in action. The Julia session on the left echoes each call from Excel on the right, once `display_results(true)` has been called (the formula at A7 does this). The annotations in brown text ("Formula at...") are there to make the demo clearer; they won't appear when you try CallFromExcel for yourself. To replay the GIF, refresh your browser (F5). Things to look for:
 * **Complex numbers (E13).** `eigvals` returns the eigenvalues of the matrix in A13:C15 - something Excel has no function for. They're complex, and come back as text in the format of Excel's `COMPLEX` function, such as `1-2i`, which Excel's `IMREAL`, `IMSUM` etc. understand. See [Marshalling](marshalling.md).
 * **Your own worksheet function (A18 and B21).** `@excel` turns a one-line Julia function into a worksheet function, `jl.birthday`, which Excel then offers as you type `=jl.`. With `broadcast=true`, it works over the range A21:A26: in a group of 23 people, it's more likely than not that two share a birthday. See [Your own worksheet functions](own_functions.md).
 * **Exact arithmetic (A29 and A31).** Julia's arbitrary-precision integers give 60! exactly, all 82 digits. Excel's `FACT` gets only the first 15 right.

![Calling Julia from Excel: JuliaLaunch, eigenvalues with JuliaCall, a Julia function made into the worksheet function jl.birthday with @excel, and a 60-digit factorial, with the Julia REPL echoing each call](assets/images/demo.gif)
