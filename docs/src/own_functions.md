# Your own worksheet functions

Instead of `=JuliaCall("birthday", A1)`, a Julia function can be a worksheet function of its own, `=jl.birthday(A1)`. Mark it with `@excel`:

```julia
"""
    birthday(people, days=365)

The probability that, in a group of people, at least two share a birthday.

# Arguments
- `people`: the number of people in the group.
- `days`: the number of days in the year.
"""
@excel broadcast=true function birthday(people, days=365)
    1 - prod((days - k) / days for k in 0:people-1)
end
```

The docstring does double duty: as well as documenting the function in Julia, it gives Excel its help. As you type the formula, a tooltip shows the function's arguments, its description (the docstring's text after the signature, however long) and a description of the argument you're on (from the `# Arguments` list). The Insert Function (fx) dialog shows them too. There's nothing to register by hand and no separate file to keep in step: change the docstring, re-include the file, and Excel's help changes with it.

![Typing =jl.birthday(23 in a cell, with a tooltip showing the function's arguments, its description and that of the argument being typed, all taken from the docstring](assets/images/birthday.png)

Include the file - with [`JuliaInclude`](@ref juliainclude), or the ribbon's Include button - and `=jl.birthday(23)` works in any cell of any open workbook, returning 0.507: in a group of just 23 people, it's more likely than not that two share a birthday. `broadcast=true` makes it work on ranges too: with the numbers 1 to 60 in A1:A60, `=jl.birthday(A1:A60)` returns a column of 60 probabilities, ready to chart. Typing `=jl.` lists all such functions. A Julia function that's already defined, including one from a package, can be made available without changing its definition with `expose_to_excel`, for example `expose_to_excel("hypot")`, or `expose_to_excel(LinearAlgebra.det)` for `=jl.det(A1:C3)`.

`@excel` and `expose_to_excel` take the same options:

|Option|Description|
|:-----|:----------|
|`name`|The Excel name. Default `"jl."` followed by the Julia name. The prefix keeps your functions apart from Excel's own (when names clash, Excel's built-in function wins) and from cell references: `abc123` is a cell, `jl.abc123` isn't. A name without it, such as `name="BIRTHDAY"`, is allowed. A name Excel can't use is refused with an error saying why: one with characters Excel doesn't allow (`push!`), one Excel would read as a cell reference, one beginning with `Julia` (reserved for the add-in's functions), or one differing only in case from a name already in use, since Excel ignores case.|
|`description`, `argdescriptions`|Descriptions of the function and of each argument, for the tooltip shown as you type and the Insert Function dialog. By default they come from the docstring: the text after the signature, up to the first heading such as `# Arguments` or `# Examples`, and the `# Arguments` list. The tooltip shows them in full, keeping paragraphs and list items, but leaving out code blocks, admonitions such as `!!! note`, footnotes, and Markdown marks such as backticks; simple LaTeX maths such as `x^p \pmod m` becomes plain text, `x^p (mod m)`. The Insert Function dialog, which Excel limits to 255 characters, shows only the description's first paragraph and the start of each argument's description.|
|`broadcast`|Which arguments, given a range, are broadcast over - see below. Default `false`, none.|
|`handle`|`true` to return a [handle](handles.md) to the result, which stays in Julia, rather than the result itself - see below. Default `false`.|
|`volatile`|`true` to recalculate at every calculation, as Excel's `NOW` and `RAND` do - see below. Default `false`.|

See also [`@excel`](@ref) and [`expose_to_excel`](@ref) in the [Julia API](api.md).

## Points to note

### Optional arguments
Arguments with default values (`days=365`) are optional: leave them out at the end of a call, as in `=jl.birthday(23)`, and Julia uses the defaults; give them to override the defaults, as in `=jl.birthday(23, 366)`. Leaving out a required argument (`=jl.birthday()`), or one before an argument that is given (`=jl.birthday(, 366)`), is an error naming it. Keyword arguments aren't available as worksheet arguments; use [`JuliaCallNamedArgs`](@ref juliacallnamedargs) for those.

### Which method
Which method runs is up to Julia's dispatch, from the arguments the formula gives. But Excel shows one method's arguments and description, and needs to know which arguments can be left out. `@excel` follows the method it's attached to. `expose_to_excel` follows the method with the most arguments, not counting methods with a variable number of arguments (`f(x...)`), unless told otherwise:

- `nargs=n` picks the method with `n` arguments, counting those with default values, and the most general if there are several: `expose_to_excel(eigvals; nargs=1)` gives `=jl.eigvals(A)`, described as eigenvalues of a matrix.
- `method=m` picks the method `m` itself, as Julia's `which` returns it: `expose_to_excel(quantile; method=which(quantile, (AbstractVector, Real)))` gives `=jl.quantile(v, p)`.

With `expose_to_excel`, an argument is optional if a method without it takes the same first arguments, going by their names: those with default values, as with `@excel`, and those of other methods, as in `eigvals(A)` alongside `eigvals(A, vl, vu)`, where `=jl.eigvals(A1:C3)` and `=jl.eigvals(A1:C3, 0, 5)` both work.

### Ranges are passed whole
By default a range arrives in Julia as a matrix (a single cell as a single value), as with `JuliaCall`. An argument declared `::AbstractVector` receives a vector, from a single cell, a row or a column.

### Broadcasting
For a function written for single values, `broadcast` makes it work on ranges: a range given to a broadcasting argument is broadcast over, as Julia's `f.(x, y)` does, in one call from Excel, and the result spills. `broadcast=true` broadcasts every argument, except those declared as arrays (`w::AbstractVector`), which are passed whole; `broadcast=(:x, :y)`, or `broadcast=:x` for one, names the arguments to broadcast. For example, `birthday` above is marked `broadcast=true`, so `=jl.birthday(A1:A60)` returns a column of 60 probabilities, and with 365 and 366 in B1:C1, `=jl.birthday(A1:A60, B1:C1)` - a column against a row - a 60 by 2 table. Without `broadcast=true`, `birthday` would receive A1:A60 as a matrix, and fail. Ranges broadcast together must have the same number of rows, or one of them a single row, and likewise for columns; otherwise the error names the two arguments (where Excel would pad with `#N/A`). A broadcast function that returns an array for each element gives an error, as the result can't be shown in one range.

### Returning a handle
For a function whose result belongs in Julia rather than on the sheet - a fitted model, a large matrix, a dictionary - use `handle=true`, and the worksheet function returns a [handle](handles.md) to it, as `JuliaCallHandle` does. For example, with `@excel handle=true squarearray(n) = reshape(1:Int(n)^2, Int(n), Int(n))`, `=jl.squarearray(1000)` in A1 returns a handle such as `jl:ReshapedArray#1@k3x9`, and `=JuliaCall("sum", A1)` sums the million elements without them ever reaching the sheet. Handles' rules apply: the same arguments give the same object, built once, and it's freed when no formula uses it. With broadcasting, the handle is to the whole broadcast result. Excel's description of the function ends "Returns a handle.", and `=JuliaCall("identity", jl.squarearray(3))` gets the result itself.

### Volatile functions
Excel recalculates a cell when its inputs change, so a function that reads something Excel can't see - a Julia global set by `JuliaSetVar` or `JuliaEval`, a file, a database, the clock, random numbers - can show an out-of-date result, and a function with no arguments is recalculated only by Ctrl+Alt+F9. With `volatile=true`, as in `@excel volatile=true latest_price(ticker) = ...`, Excel recalculates it at every calculation, as it does `NOW` and `RAND`. Use it sparingly: every calculation (every edit, in automatic calculation) calls Julia for each cell using the function, and recalculates the cells that depend on them. `volatile=true` can't be combined with `handle=true`, as a handle keeps its object while the arguments are unchanged.

### When functions are registered
After `JuliaLaunch`, `JuliaInclude` and `JuliaEval`, whether in a worksheet formula or called from VBA, and the ribbon's Launch Julia and Include buttons, the add-in registers any functions that have been exposed since it last did, once Excel is next idle (for VBA, after the macro ends). Functions exposed from the Julia REPL are registered by the ribbon's Register Functions button, or from VBA with `Application.Run "JuliaRegisterFunctions"`, which registers them straight away. Registered functions stay registered until Excel closes: a function no longer exposed in a new Julia session gives an error saying so.

### Formulas typed too soon show `#NAME?`
A formula that uses a function before it is registered shows `#NAME?`, and goes on doing so after registration, until it is re-entered (select it, press F2, then Enter). This doesn't affect saved workbooks: reopened before Julia is running, their cells keep their saved values, and recalculate correctly once the functions are registered (in manual calculation mode, at the next recalculation). VBA code that writes such formulas should run `Application.Run "JuliaRegisterFunctions"` first.

### Changing a function
Change its code and re-include the file: the worksheet function calls whatever the Julia function now does, with no need to register again. (Cells using it aren't recalculated by the change. Use the ribbon's [Rebuild Objects and Recalculate All](ribbon.md), or press Ctrl+Alt+F9 - except for cells with handles, including those of functions exposed with `handle=true`, which Ctrl+Alt+F9 doesn't rebuild.) Changing its arguments needs it to be exposed again, which re-including a file with `@excel` does.

### From VBA
Call the Julia function itself, as in `jl.JuliaCallVBA("birthday", 23)` (see [Calling from VBA](vba.md)), rather than the worksheet function through `Application.Run("jl.birthday", 23)`. That avoids a detour through Excel, allows results a worksheet can't hold (such as a dictionary), and makes the code independent of whether the function has been registered. Use the Julia name, not the Excel name, and leave out optional arguments as usual. The `@excel` options don't apply. To broadcast, add a `.` to the name, as in `jl.JuliaCallVBA("birthday.", sizes)`, which broadcasts over every argument. For a function with `handle=true`, `jl.JuliaCallHandle("squarearray", 1000)` returns a handle that lasts until `jl.JuliaHandleRelease` frees it, whereas through `Application.Run` the handle is freed straight away.
