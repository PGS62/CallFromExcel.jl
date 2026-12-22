"""
    CallFromExcel

Call Julia from Microsoft Excel: from worksheet formulas such as `=JuliaCall("sum", A1:A10)` and
`=JuliaEval("1+1")`, and from VBA. An Excel add-in starts Julia, which serves it over a local
connection; arguments and results travel as Excel's own values - numbers, strings, dates, errors
and arrays of them. Your own Julia functions can also become worksheet functions,
`=jl.myfunction(A1)`, and Julia objects can stay in Julia and be passed between formulas as handles.

Documentation: https://pgs62.github.io/CallFromExcel.jl/stable/

# Getting started

```julia
using Pkg; Pkg.add("CallFromExcel")
using CallFromExcel; CallFromExcel.installme()   # install the Excel add-in (again after each update)
```

Then, in Excel, `=JuliaLaunch()` starts Julia, and `=JuliaCall("sqrt", 2)` calls it.

# The package's functions and variables

Your own worksheet functions:
  - `@excel` - mark a function definition, making the function a worksheet function, `=jl.f(...)`
  - `expose_to_excel` - the same for a function that is already defined

Serving Excel (`JuliaLaunch` does this for you):
  - `serve_xl` - attach this Julia session to an Excel that is already running
  - `display_results` - show each call from Excel, and its result, in this REPL
  - `server_status`, `stop_server` - whether this session is serving Excel; stop serving it

Debugging a call from Excel:
  - `last_question` - the last call or expression from Excel, e.g. `"f(args_from_xl...)"`
  - `last_answer` - its result
  - `args_from_xl`, `kwargs_from_xl` - the arguments it was called with (named arguments from
    `JuliaCallNamedArgs`)
  - `answer_again()` - evaluate `last_question` again, e.g. under a debugger

Values from Excel:
  - `ExcelError` - an Excel error value such as `#N/A` or `#DIV/0!`

And, not exported, `CallFromExcel.installme()` - install or update the Excel add-in.

See `?name` for each, and in the documentation:
  - Julia API: https://pgs62.github.io/CallFromExcel.jl/stable/api/
  - Debugging: https://pgs62.github.io/CallFromExcel.jl/stable/debugging/
"""
module CallFromExcel
export serve_xl, display_results, last_question, last_answer, answer_again, args_from_xl,
       kwargs_from_xl,
       ExcelError, server_status, stop_server, expose_to_excel, @excel

using DataFrames: DataFrames, DataFrame, Missing
using Dates: Dates, Date, DateTime
using HTTP: HTTP
using Printf: @sprintf
using Random: RandomDevice, randstring
using Sockets: Sockets

const global xlpid = Ref(0)
const global commsfolder = Ref("")
const global xlport = Ref(0)
const global session_token = Ref("")
const global server_token = Ref("")
const global _atexit_registered = Ref(false)
const global _display_results = Ref(false)
const global _server = Ref{Any}(nothing)
# For _watch_excel: seconds between checks that Excel is still running (shortened by the tests),
# and a counter bumped by each start_server and stop_server, so a watcher for an earlier server
# stands down rather than stopping a newer one.
const global _watch_interval = Ref(5.0)
const global _server_generation = Ref(0)
# Set by _watch_excel when the Excel being served has closed, for the window title; cleared by
# setxlpid.
const global _excel_closed = Ref(false)

"""
    ExcelError(code::Int)

Represents an Excel error value (e.g. `#DIV/0!`, `#N/A`) received from Excel. Decoded from
the wire format's Error type (see `decode_from_xl` in wireformat.jl) and re-encoded the
same way by `encode_for_xl`, so an Excel error round-trips through Julia
unchanged - e.g. `JuliaCall("identity", SomeErrorCell)` returns the same error.

A Julia function that isn't written to expect an Excel error, and receives one where it
expects an ordinary value, fails immediately with a `MethodError`. Functions that want to
handle Excel errors explicitly can dispatch on this type, e.g. `myfunc(::ExcelError) =
missing` to swallow them, or `myfunc(e::ExcelError) = e` to propagate them onward
unchanged.

The numeric code is stored as-is, with no validation against the current list of known
Excel error codes - Excel could add new ones in future versions, and any code
decodes/re-encodes identically regardless of whether it's recognised (see
`EXCEL_ERROR_NAMES` below, used only for display).
"""
struct ExcelError
    code::Int
end

# Display names for known Excel error codes, purely for a friendlier `show` - a code not in this
# table (e.g. a future Excel error not yet known to this package) still round-trips correctly,
# just without a friendly name.
const EXCEL_ERROR_NAMES = Dict(
    2000 => "#NULL!",
    2007 => "#DIV/0!",
    2015 => "#VALUE!",
    2023 => "#REF!",
    2029 => "#NAME?",
    2036 => "#NUM!",
    2042 => "#N/A",           # no trailing "!"
    2043 => "#GETTING_DATA",  # no trailing "!"
    2045 => "#SPILL!",
    2046 => "#CONNECT!",
    2047 => "#BLOCKED!",
    2048 => "#UNKNOWN!",
    2049 => "#FIELD!",
    2050 => "#CALC!",
)

Base.show(io::IO, e::ExcelError) = print(io, get(EXCEL_ERROR_NAMES, e.code, "#ERROR($(e.code))!"))

include("comms.jl")
include("wireformat.jl")
include("handles.jl")
include("expose.jl")

end