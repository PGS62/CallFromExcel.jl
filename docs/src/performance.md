# Performance and alternatives

## Performance
Calls are fast: a simple call takes about 0.2 milliseconds, and `=JuliaCall("sort", A1:A1000000)` sorts a million numbers in about 0.3 seconds, including sending them to Julia and back. That's twice as fast as Excel's own `=SORT(A1:A1000000)`, which takes about 0.6 seconds, and about a quarter of the time taken by CallFromExcel's predecessor, JuliaExcel. See the [changelog](https://github.com/PGS62/CallFromExcel.jl/blob/main/CHANGELOG.md) for more timings.

Sending data is usually the larger cost, and the one you can avoid. If many formulas use the same large range, or a result that's expensive to build, keep it in Julia as a [handle](handles.md): it is sent or built once, and each formula then sends only the handle's short text. Handles are cheap: 2,000 cells each creating a handle calculate in under a second (0.5 to 0.9 seconds in tests), and 2,000 `JuliaCall`s using them in about 0.3 seconds.

## Alternatives
Apart from CallFromExcel's own predecessor, [JuliaExcel](https://github.com/PGS62/JuliaExcel.jl), there is one other method of calling Julia from Excel of which I am aware: [JuliaInXL.jl](https://github.com/JuliaComputing/JuliaInXL.jl).

JuliaComputing (now JuliaHub) made JuliaInXL open source in October 2021; it previously required a licence for commercial use. When last checked (November 2026), JuliaInXL did not support dynamic array formulas or calling Julia from VBA. Filling those gaps was why I wrote JuliaExcel, this project's predecessor, in 2021.

Early versions of JuliaExcel were slower than JuliaInXL, both in latency and in moving data between Excel and Julia. That has since reversed: in tests (see `workbooks/CallFromExcel-Compare.xlsm` in the repository), CallFromExcel was between 2 and 29 times faster. For example, a simple call takes about 0.8 milliseconds with JuliaInXL and about 0.2 milliseconds with CallFromExcel. Sorting a million numbers takes about 5.5 seconds with `=jlcall("sort", A1:A1000000)` and about 0.3 seconds with `=JuliaCall("sort", A1:A1000000)`.

For LibreOffice Calc rather than Excel, there is [CallFromCalc](https://github.com/TimG1964/CallFromCalc.jl), Tim Gebbels' separate package, inspired by CallFromExcel.
