"""
    setxlpid(pid::Int64)
Set the process id of the instance of Excel that the current Julia process is serving.
"""
function setxlpid(pid::Int64)
    xlpid[] = pid
    _excel_closed[] = false
    settitle()
    println("xlpid set to $pid")
    nothing
end

"""
    getxlpid()
Returns the process id of the instance of Excel that the current Julia process is serving.
"""
function getxlpid()
    xlpid[] == 0 && throw("setxlpid has not been called in this Julia session, it must be \
        called to set the process id of the active Excel session")
    xlpid[]
end

"""
    serve_xl(show_results::Bool=true, pid::Integer=0)

Attaches this Julia session to an Excel process, so it responds to `JuliaCall`/`JuliaEval`
requests from that Excel session exactly as if it had been launched by the `JuliaLaunch()`
worksheet function.

`show_results` is passed to `display_results` - it defaults to `true` here, since attaching
an interactive session like this is exactly when seeing each call and its result echoed to
the REPL is most useful.

`pid` identifies the Excel process to attach to. Leave it at its default of `0` to attach
to the single running Excel process automatically - if none is found, or more than one is,
throws an error explaining how to call `serve_xl` with `pid` given explicitly. Get `pid`
from Excel's `JuliaExcelPID()` worksheet function.

Given explicitly, `pid` is checked against the running Excel processes (Windows only - this check
is skipped, not enforced, when Julia itself is running under WSL) and an error thrown if it doesn't
match one, rather than silently starting a server nothing will ever connect to.

Also throws if Excel already has another Julia session listening for it (e.g. one launched via
`JuliaLaunch`, or attached earlier with `serve_xl` itself) - starting a second one wouldn't do
anything useful, since Excel would keep talking to whichever session it's already connected to.
Stop that session first (e.g. call `stop_server()` there, or close it) before attaching this one.
"""
function serve_xl(show_results::Bool=true, pid::Integer=0)
    if pid == 0
        pids = _running_excel_pids()
        if isempty(pids)
            throw("No running Excel process was found. Open Excel and try again, or call \
                serve_xl(show_results, pid) directly, passing the process id from Excel's \
                JuliaExcelPID() worksheet function.")
        elseif length(pids) > 1
            throw("Found $(length(pids)) running Excel processes (process ids: $(join(pids, ", "))) - \
                call serve_xl(show_results, pid) directly instead, passing the process id of the \
                Excel session to attach to, from its JuliaExcelPID() worksheet function.")
        end
        pid = only(pids)
    elseif Sys.iswindows() && !(pid in _running_excel_pids())
        throw("No running Excel process has process id $pid. Check the value returned by Excel's \
            JuliaExcelPID() worksheet function.")
    end
    _attach_to_excel(show_results, pid)
end

"""
    _attach_to_excel(show_results::Bool, pid::Integer)
Does the actual work of attaching to Excel process `pid`, once `serve_xl` has decided (or
validated) it. Split out from `serve_xl` so it can be tested directly, without needing a real
Excel process for `serve_xl`'s own validation to accept.

Throws if a Julia session is already listening on the port last recorded for `pid` - starting a
second server in that case wouldn't do anything useful: Excel would keep talking to whichever
session it's already connected to, and this one would just sit there receiving nothing. Stop the
other session first (e.g. call `stop_server()` there, or close it) before attaching this one.
"""
function _attach_to_excel(show_results::Bool, pid::Integer)
    setxlpid(Int64(pid))
    comms_folder(_default_commsfolder())
    if isfile(portfile())
        lines = readlines(portfile())   # port, then session token
        existing_port = isempty(lines) ? nothing : tryparse(Int, strip(lines[1]))
        if existing_port !== nothing && existing_port > 0 && _port_is_listening(existing_port)
            throw("Excel (process id $pid) already has a Julia session listening on port \
                $existing_port - stop that session first (e.g. call stop_server() there, or \
                close it), then call serve_xl again.")
        end
    end
    display_results(show_results)
    start_server()
end

"""
    _port_is_listening(port::Integer)::Bool
Returns whether something is currently listening on the given local port. Used by
`_attach_to_excel` to detect a live Julia session already serving the target Excel process before
starting a new one.
"""
function _port_is_listening(port::Integer)::Bool
    try
        close(Sockets.connect("127.0.0.1", port))
        true
    catch
        false
    end
end

"""
    _running_excel_pids()::Vector{Int}
Returns the process ids of all running Excel.exe processes, found via the Windows `tasklist`
utility. Used by `serve_xl` to find the single Excel process to attach to automatically.
"""
function _running_excel_pids()::Vector{Int}
    Sys.iswindows() || throw("Automatic Excel process detection needs Windows - call \
        serve_xl(show_results, pid) directly instead, passing the process id \
        from Excel's JuliaExcelPID() worksheet function.")
    pids = Int[]
    for line in readlines(`tasklist /FI "IMAGENAME eq EXCEL.EXE" /FO CSV /NH`)
        fields = split(line, "\",\"")
        length(fields) >= 2 && push!(pids, parse(Int, fields[2]))
    end
    pids
end

"""
    display_results(switch::Bool)
Switch on or off display in the REPL of both the incoming expression/function call from
Excel and the value returned to Excel, for calls via `JuliaCall` and `JuliaEval`.

"""
function display_results(switch::Bool)
    _display_results[] = switch
    "Results from JuliaCall/JuliaEval $(switch ? "will" : "will not") display in REPL"
end

"""
    display_results()
Returns whether display in the REPL of results of calls from Excel is currently switched on.
"""
display_results() = _display_results[]

"""
    comms_folder()
Returns the name of the comms folder used by CallFromExcel. See also `comms_folder(folder)`.
"""
function comms_folder()
    commsfolder[] == "" && throw("commsfolder has not been set")
    commsfolder[]
end

"""
    comms_folder(folder::String)
Sets the name of the comms folder used by CallFromExcel to `folder`. See also `comms_folder()`.
"""
comms_folder(folder::String) = (commsfolder[] = folder)

"""
    _default_commsfolder()::String
The comms folder the add-in uses (FileUtils.LocalTemp in the C# code): "@CallFromExcel" in the
folder .NET's `Path.GetTempPath()` returns. Used by `serve_xl`, which, unlike `JuliaLaunch`, isn't
told the folder by Excel.

On Windows, Julia's `tempdir()` calls the same Win32 function as `Path.GetTempPath()`
(GetTempPathW, which reads TMP before TEMP), so the two always agree. Under WSL, asks Windows
PowerShell for `Path.GetTempPath()` and converts the result with `wslpath`.
"""
function _default_commsfolder()
    if Sys.iswindows()
        joinpath(tempdir(), "@CallFromExcel")
    elseif Sys.islinux()
        wintemp = try
            readchomp(`powershell.exe -NoProfile -NonInteractive -Command "[IO.Path]::GetTempPath()"`)
        catch
            throw("Cannot find Windows' temp folder: running powershell.exe failed. serve_xl \
                needs Julia running on Windows, or under WSL with Windows executables on the PATH.")
        end
        joinpath(readchomp(`wslpath -u $(strip(wintemp))`), "@CallFromExcel")
    else
        throw("operating system not supported")
    end
end

"""
    installme()

Install CallFromExcel's Excel add-in for the current user, from this version of the package,
and uninstall JuliaExcel's add-in if present. Needs no admin rights. Close Excel first: the
installer stops with an error if Excel is running.

Run it after installing CallFromExcel, and again after each update: the add-in and the Julia
package must be the same version. If they aren't, Excel says so on launching Julia.
"""
function installme()
    Sys.iswindows() || throw("CallFromExcel.installme (which installs a Microsoft Excel \
        addin) can only be run from Julia on Windows")
    # The add-in installed is the one shipped with the loaded package, so it must be the
    # package the environment now has - not an older one still loaded in this session.
    stale = stale_session_message(pathof(@__MODULE__), Base.locate_package(Base.PkgId(@__MODULE__)))
    stale === nothing || error(stale)
    installscript = normpath(joinpath(@__DIR__, "..", "dotnet-addin", "installer", "Install.ps1"))
    exefile = "C:/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"
    isfile(exefile) || throw("Cannot find PowerShell at '$exefile'")
    isfile(installscript) || throw("Cannot find install script at '$installscript'")
    # Blocking (unlike the old xlam-era installer this replaced, which ran non-blocking so an
    # interactive REPL session stayed responsive while the user clicked through its dialogs) -
    # the new installer is non-interactive and fast, so there's nothing to stay responsive for,
    # and blocking lets any failure (e.g. the add-in not built yet, or Excel still running)
    # surface immediately here rather than silently in a detached background process.
    # The installer prints its own explanation of any failure, so report just that it failed,
    # not the ProcessFailedException that would repeat the command line under a stacktrace.
    p = run(ignorestatus(`$exefile -ExecutionPolicy Bypass -NoProfile -File $installscript`))
    success(p) || error("The Excel add-in was not installed: see the message above.")
    nothing
end

"""
    stale_session_message(loaded, current)::Union{String,Nothing}
A message for `installme()` if this Julia session's CallFromExcel (`loaded`, its main file) isn't
the one the active environment would load now (`current`, as `Base.locate_package` finds it), or
`nothing` if it is (or the environment no longer has the package). That happens when the package
is updated in a session that had already loaded it: Julia keeps the loaded version, and
installme() would then install that version's add-in - an old one, or none at all if updating
deleted its folder.
"""
function stale_session_message(loaded, current)
    (loaded === nothing || current === nothing) && return nothing
    same(a, b) = Sys.iswindows() ? lowercase(normpath(a)) == lowercase(normpath(b)) : normpath(a) == normpath(b)
    same(loaded, current) && return nothing
    "This Julia session loaded CallFromExcel from $(dirname(dirname(loaded))), but the active \
     environment now has a different version, in $(dirname(dirname(current))) - most likely it \
     was updated after this session loaded it. installme() would install the add-in for the \
     loaded version, so restart Julia, then run: using CallFromExcel; CallFromExcel.installme()"
end

# Written by Install.ps1 as its last step: the version of the add-in it installed.
installed_version_file() =
    joinpath(get(ENV, "APPDATA", ""), "Microsoft", "AddIns", "CallFromExcel", "version.txt")

"""
    addin_install_reminder(versionfile, pkgver)::Union{String,Nothing}
A reminder to run `installme()` if `versionfile` (see `installed_version_file`) shows the Excel
add-in isn't installed, or is older than `pkgver`, or to update the package if the add-in is
newer (`installme()` would then downgrade the add-in); otherwise `nothing`. Used by
`__init__`, so that `using CallFromExcel` in the REPL after `Pkg.add` or an update says what
to do next. Can't tell if the add-in was later removed some other way, e.g. by unticking it in
Excel's Add-ins dialog.
"""
function addin_install_reminder(versionfile::AbstractString, pkgver)
    fix = "Close Excel, then run CallFromExcel.installme()."
    isfile(versionfile) || return "CallFromExcel's Excel add-in is not installed. $fix"
    installed = strip(read(versionfile, String))
    installed == string(pkgver) && return nothing
    installedver = tryparse(VersionNumber, installed)
    if installedver !== nothing && installedver > pkgver
        # installme() as well, since the update may go past the add-in's version; in a new
        # session, as this one has the old version loaded.
        fix = "Update the package with: using Pkg; Pkg.update(\"CallFromExcel\"). Then close Excel, \
               restart Julia and run: using CallFromExcel; CallFromExcel.installme()"
    end
    "CallFromExcel's Excel add-in is version $installed, but this CallFromExcel package is \
     version $pkgver. $fix"
end

function __init__()
    # Only in an interactive session on Windows: not under WSL (the add-in is installed from
    # Windows Julia), and not in tests or scripts.
    if Sys.iswindows() && isinteractive()
        msg = addin_install_reminder(installed_version_file(), pkgversion(@__MODULE__))
        msg === nothing || @info msg
    end
end

portfile() = joinpath(comms_folder(), "Port_$(getxlpid()).txt")

"""
    project_folder(active, default, temporary=false)::String
The folder of the active project file `active`, as given to `julia --project`, or "" if it is
Julia's default environment `default` (or there is no active project). Also "" for a temporary
environment (`--project=@temp`, `temporary`): its packages come from the default environment,
and its folder is deleted when Julia exits, so the add-in's messages name the default
environment instead.
"""
project_folder(active, default, temporary::Bool=false) =
    temporary || active === nothing || active == default ? "" : dirname(active)

# Whether Julia was started in a temporary environment (Julia 1.11 and later): by --project=@temp,
# or, without --project, by the JULIA_PROJECT environment variable - as Julia itself decides.
temporary_project() =
    (Base.JLOptions().project != C_NULL ? unsafe_string(Base.JLOptions().project) : get(ENV, "JULIA_PROJECT", "")) == "@temp"

"""
    _encode_result_for_xl(result)::String
Encode `result` for return to Excel, shared by `srv_eval_inner` and `srv_call_inner`. If
`result` itself can't be encoded (e.g. it's a type with no `encode_for_xl` method), reports
that to the Julia console and returns a failure (see `_encode_failure`) describing the problem
instead.

Callers should invoke this via `Base.invokelatest`: if `result` is a value just defined by
an `eval` earlier in the same request (e.g. `JuliaEval("f(x)=x^2")` returns the function
`f` itself), showing its type here can require looking up a global binding that didn't
exist in the world the caller's own method was compiled in, which Julia 1.12+ reports as a
"world age" warning.
"""
function _encode_result_for_xl(result)::String
    try
        encode_for_xl(result)
    catch e
        println("")
        @error "Result of type $(typeof(result)) could not be encoded for return to Excel."
        _encode_failure("Expression evaluated to a variable of type $(typeof(result)), \
            which cannot be returned to Excel because: $(e)")
    end
end

"""
    _encode_failure(message)::String

The response to Excel for a call or evaluation that failed: `"X"` followed by the message.
The add-in shows it on a worksheet as `"#<message>!"`, and raises it as an error in VBA - so
a failure is never mistaken for a string result, whatever that string looks like. Only ever
a whole response, never an element of an array.
"""
function _encode_failure(message::AbstractString)::String
    s = encode_for_xl(String(message))           # a string, with invalid characters replaced
    "X" * s[nextind(s, 1):end]
end

"""
    srv_eval_inner(expression::String)::String
Evaluate a Julia expression and return the encoded result as a string.
Called by the HTTP request handler in `start_server` for requests to `/eval`, originating
from the add-in's JuliaEval and JuliaEvalVBA.

`expression` may contain several newline-separated top-level statements - the add-in's
`ConcatenateExpressions` (JuliaFunctions.cs) reassembles a one-column range of cells by joining them with `\\n`,
one cell per line, exactly as the user typed them. `Meta.parseall` (rather than `Meta.parse`,
which only ever returns a single top-level form) is what `include_string` itself uses to turn
such a multi-statement string into one `:toplevel` expression, so it already handles `#`
comments, `#= =#` block comments and multi-line `function...end`/`begin...end` bodies spread
across cells correctly - `Main.eval` of that `:toplevel` expression evaluates each statement in
turn and yields the value of the last one.
"""
function srv_eval_inner(expression::String)::String
    expression in _ADDIN_EVALS && return _srv_addin_eval(expression)
    global last_question = expression
    if _display_results[]
        printstyled("question> ", color=:green)
        println(expression)
    end
    success = true
    global last_answer = try
        Main.eval(Meta.parseall(expression))
    catch e
        success = false
        printstyled("Something went wrong evaluating the expression: ", color=:red)
        println(expression)
        friendly_error(e)
    end
    if _display_results[] && success
        printstyled("answer> ", color=:green)
        try
            display(last_answer)
        catch e
            printstyled("(could not display result of type $(typeof(last_answer)): $e)\n", color=:red)
        end
        println("")
    end
    success ? Base.invokelatest(_encode_result_for_xl, last_answer) : _encode_failure(last_answer)
end

"""
    friendly_error(e)::String

Reports an error to both the Julia console and back to Excel, to be called from a `catch e`
block in `srv_eval_inner`/`srv_call_inner`. Prints the full error to `stdout`, including `e`'s
stacktrace via `catch_backtrace()`, for inspection in the Julia REPL - then returns a short summary
to send back to Excel as a failure (see `_encode_failure`).

The returned summary is deliberately short: only the first two lines of `showerror(io, e)` (the
exception's own message - `showerror` only appends a stacktrace when explicitly passed one, which
this call doesn't), further capped at 500 characters. Even without a stacktrace, a `MethodError`'s
"Closest candidates are:" section can run long for a heavily overloaded function (e.g. `+`), so
without this cap a single error could still flood the cell. "Julia REPL has more details and
stacktrace" points the user at where the full detail actually lives.
"""
function friendly_error(e)
    print("\n")
    showerror(stdout, e, catch_backtrace())
    io = IOBuffer()
    showerror(io, e)
    print("\n\n")
    lines = split(String(take!(io)), '\n')
    error_desc = join(filter(!isempty, strip.(first(lines, 2))), ' ')
    if length(error_desc) > 500
        error_desc = truncate(error_desc, 500) * "..."
    end
    return "$error_desc Julia REPL has more details and stacktrace"
end

"""
    split_named_args(args::AbstractVector)

Split the arguments of a call from `JuliaCallNamedArgs`/`JuliaCallNamedArgsVBA` into positional
arguments and named (keyword) arguments, returning a tuple `(positional, named)` where
`positional` is a vector and `named` a `NamedTuple`.

The arguments take the form `p1, ..., pk, ";", name1, value1, ..., namem, valuem`, mirroring
the `;` that separates positional and keyword arguments in Julia's own call syntax. The
separator is found by searching backwards from the third-from-last argument in steps of 2 -
the positions it can occupy given that pairs follow it - and taking the first `";"` found.
Searching backwards means a `";"` among the positional arguments (e.g. the delimiter in a call
to `split`) is never mistaken for the separator. The cost is that a named argument whose
*value* is `";"` must be given as the last pair, since a `";"` value in any earlier pair would
be found first.

Throws an `ArgumentError` if there is no separator, if it is not followed by a positive even
number of arguments (the most likely mistake, which would otherwise surface as a misleading
`MethodError` for the function being called), or if a name is not a valid Julia identifier or is
given more than once (Julia itself would silently use the last of repeated names when splatting).
"""
function split_named_args(args::AbstractVector)
    issep(x) = x isa AbstractString && x == ";"
    sep = 0
    for i in length(args)-2:-2:1
        if issep(args[i])
            sep = i
            break
        end
    end
    if sep == 0
        last_sep = findlast(issep, args)
        last_sep === nothing && throw(ArgumentError("No \";\" argument found to mark where the \
            named arguments start. Use JuliaCall or JuliaCallVBA to call a function without \
            named arguments"))
        n = length(args) - last_sep
        throw(ArgumentError(n == 0 ?
            "No named arguments follow the \";\" - give them after it as name-value pairs" :
            "Named arguments must be given as name-value pairs after the \";\", but an odd number \
            ($n) of arguments follow it"))
    end
    names = args[sep+1:2:end]
    values = args[sep+2:2:end]
    for name in names
        (name isa AbstractString && Base.isidentifier(name)) || throw(ArgumentError(
            "Named argument name $(repr(name)) is not a valid Julia identifier"))
    end
    for name in unique(names)
        count(==(name), names) > 1 && throw(ArgumentError(
            "Named argument `$name` is given more than once"))
    end
    args[1:sep-1], NamedTuple{Tuple(Symbol.(names))}(Tuple(values))
end

# Calls the add-in makes for its own bookkeeping - registering named worksheet functions,
# managing handles' lifetimes, JuliaHandleInfo - rather than on behalf of a formula. They
# aren't shown in the REPL with display_results, and don't replace last_question,
# args_from_xl or last_answer, which describe the user's last call: the add-in checks
# exposed_version after every JuliaEval, for instance, which would otherwise leave
# answer_again() repeating that check. (handle_create and friends aren't here: they run the
# user's code, so they are shown and recorded like any other call.)
const _ADDIN_CALLS = Set(["CallFromExcel.exposed_version", "CallFromExcel.exposed_functions",
    "CallFromExcel.handle_session", "CallFromExcel.handle_count", "CallFromExcel.handle_list",
    "CallFromExcel.handle_free"])

# The same, for /eval: the ribbon asks whether display_results is on, to show its check box.
const _ADDIN_EVALS = Set(["CallFromExcel.display_results()"])

struct _DecodeFailure
    e::Any
end

function _srv_addin_call(decoded)::String
    try
        fn = getfield(@__MODULE__, Symbol(chopprefix(first(decoded), "CallFromExcel.")))
        Base.invokelatest(_encode_result_for_xl, Base.invokelatest(fn, decoded[2:end]...))
    catch e
        _encode_failure(sprint(showerror, e))
    end
end

function _srv_addin_eval(expression::String)::String
    try
        Base.invokelatest(_encode_result_for_xl, Main.eval(Meta.parseall(expression)))
    catch e
        _encode_failure(sprint(showerror, e))
    end
end

"""
    srv_call_inner(payload::String; named_args::Bool=false)::String

Decode `payload` (in the CallFromExcel wire format - a 1D array whose first element is a
function name and remaining elements are its arguments), call the named function, and
return the encoded result as a string. Called by the HTTP request handler in `start_server`
for requests to `/call`, originating from the add-in's JuliaCall and JuliaCallVBA (and the other
functions that call a named Julia function: JuliaSetVar, JuliaInclude, handles, named worksheet
functions), and with `named_args=true` for requests to `/callkw`, originating from JuliaCallNamedArgs and
JuliaCallNamedArgsVBA. In that case the arguments are split into positional and named
arguments by `split_named_args`, the named ones being saved in `kwargs_from_xl`.

A request naming `CallFromExcel._call_exposed` (a named worksheet function, `=jl.f(...)`) calls
the exposed function directly, with its arguments prepared by `_exposed_args`, so that
`last_question` and `args_from_xl` describe a call of `f` itself.

Avoids the `Meta.parseall` of a literal expression that `srv_eval_inner` requires, which is
slow for large arrays of arguments.

A trailing "." on the function name (e.g. "f.") requests broadcasting, matching Julia's
`f.(...)` call syntax. That syntax is a transform on the call site itself (it lowers to
`broadcast(f, ...)`) rather than a property of a standalone function reference, so "f."
can't just be handed to `Meta.parse` as-is - the dot is stripped before resolving the
function, and `broadcast` is called explicitly instead of a plain call. As with `f.(x; k=v)`
in Julia, named arguments are passed unchanged to every call, not broadcast over.
"""
function srv_call_inner(payload::Union{String,Vector{UInt8}}; named_args::Bool=false)::Union{String,Vector{UInt8}}
    # A Vector{UInt8} payload is a call container in the binary wire format (binary.jl,
    # PROTOTYPE), whose reply is binary too when the result allows (encode_result_binary).
    binary = payload isa Vector{UInt8}
    # Decoded first, so that the add-in's own calls can be told apart before anything is
    # recorded; a payload that can't be decoded fails below, as any other call would.
    t_start = _timing_now()
    decoded = try
        binary ? decode_call_container(payload) : decode_from_xl(payload)
    catch e
        _DecodeFailure(e)
    end
    t_decoded = _timing_now()
    if !named_args && decoded isa AbstractVector && !isempty(decoded) && first(decoded) in _ADDIN_CALLS
        return _srv_addin_call(decoded)
    end
    fn_name = "<unknown>"
    global args_from_xl = ["<unknown>"]
    global kwargs_from_xl = NamedTuple()
    broadcasting = false
    success = true
    kwpart = named_args ? "; kwargs_from_xl..." : ""
    exposed_name = nothing
    global last_answer = try
        decoded isa _DecodeFailure && throw(decoded.e)
        fn_name = decoded[1]::String
        if fn_name == "CallFromExcel._call_exposed"
            # A named worksheet function (=jl.f(...)). Shown in the REPL as a call of f itself,
            # with args_from_xl as f receives them (see _exposed_args), not as the call of
            # _call_exposed that carries it.
            exposed_name = decoded[2]::String
            e = _exposed_entry(exposed_name)
            fn_name = _repl_name(e.f)
            fn_to_call = e.f
            # As received, in case _exposed_args throws (ranges that don't fit together).
            args_from_xl = decoded[3:end]
            broadcasting = any(e.bcast)
            args_from_xl, broadcasting = _exposed_args(exposed_name, e, args_from_xl)
        else
            broadcasting = endswith(fn_name, ".")
            broadcasting && (fn_name = chop(fn_name))
        end
        global last_question = broadcasting ? "$fn_name.(args_from_xl...$kwpart)" : "$fn_name(args_from_xl...$kwpart)"
        if _display_results[]
            printstyled("question> ", color=:green)
            println(last_question)
        end
        if exposed_name === nothing
            fn_to_call = Main.eval(Meta.parse(fn_name))         # fast: parses only the short function name
            args_from_xl = decoded[2:end]
            named_args && ((args_from_xl, kwargs_from_xl) = split_named_args(args_from_xl))
        end
        # invokelatest, as well as the one around this whole function: evaluating fn_name can
        # itself define a method - "(x->2x)" defines an anonymous function - which this
        # function's world, fixed when it was entered, can't see ("method too new"). Each such
        # call defines and compiles a new function, so it's fine occasionally, but leaks memory
        # if repeated many times.
        if broadcasting
            result = Base.invokelatest(broadcast, (xs...) -> fn_to_call(xs...; kwargs_from_xl...), args_from_xl...)
            exposed_name === nothing ? result : _check_broadcast_result(exposed_name, result)
        else
            Base.invokelatest(fn_to_call, args_from_xl...; kwargs_from_xl...)
        end
    catch e
        success = false
        global last_question = broadcasting ? "$fn_name.(args_from_xl...$kwpart)" : "$fn_name(args_from_xl...$kwpart)"
        printstyled("Something went wrong calling the Julia function $fn_name", color=:red)
        print(" from Excel against\narguments saved in args_from_xl", named_args ? " and kwargs_from_xl" : "")
        print(" (overwritten by the next call),")
        print(" so\nthe error should be reproducible from here with '$last_question'.\n\n")
        friendly_error(e)
    end
    if _display_results[] && success
        printstyled("answer> ", color=:green)
        try
            display(last_answer)
        catch e
            printstyled("(could not display result of type $(typeof(last_answer)): $e)\n", color=:red)
        end
        println("")
    end
    t_called = _timing_now()
    reply = success ? Base.invokelatest(binary ? encode_result_binary : _encode_result_for_xl, last_answer) :
                      _encode_failure(last_answer)
    t_encoded = _timing_now()
    _call_timing[] = string("decode=", _timing_ms(t_start, t_decoded), " call=", _timing_ms(t_decoded, t_called),
        " encode=", _timing_ms(t_called, t_encoded), " gc=", _timing_gc_ms(t_start, t_encoded),
        " ", _bin_encode_phases[])
    reply
end

# Server-side timing of a call, sent back in the X-CallFromExcel-Timing header (_text_response):
# for performance work (bench/Run-ExcelBench.ps1, through the add-in's JuliaCallDiagTimed).
# srv_call_inner sets _call_timing; the request handler adds its own body conversion and total.
const _call_timing = Ref("")
_timing_now() = (time_ns(), Base.gc_time_ns())
_timing_ms(a, b) = string(round((b[1] - a[1]) / 1e6; digits=1))
_timing_gc_ms(a, b) = string(round((b[2] - a[2]) / 1e6; digits=1))

"""
    answer_again()

Evaluates `last_question` again, and you can wrap it with `@enter` or your own debugging tools.
Useful for interactively debugging a `JuliaCall`/`JuliaEval` that failed (or just misbehaved) when
called from Excel, without needing to repeat the call from there.

Uses `Meta.parseall` rather than `Meta.parse` since `last_question` set by `srv_eval_inner` can be
a multi-statement, newline-separated string (see its docstring) - `Meta.parseall` also handles the
single-statement string that `srv_call_inner` sets `last_question` to, so this is correct either way.

See also `last_question`, `last_answer`, `args_from_xl`.
"""
answer_again() = Main.eval(Meta.parseall(last_question))

"""
    start_server(start::Int=2700)
Start an HTTP server on a free local port that handles evaluation requests from Excel,
trying up to 100 candidate ports starting from `start`. Requests to `/eval` go to
`srv_eval_inner`, and to `/call` and `/callkw` to `srv_call_inner`. `/ping` is answered with 200
and no side effects (the add-in's liveness check). Any other path gets a 404 response. Tries the real bind directly rather
than probing with a separate test-listener first: a probe-then-release check has a gap
between "verified free" and the real bind moments later, during which another process (e.g.
an orphaned Julia session from a previously-closed Excel session) could still be holding
the port - or, since HTTP.jl's server binds with `reuseaddr=true`, could appear to succeed
even though something else is already listening there. Retrying on the real bind failure
avoids relying on that separate check being reliable.

Writes the chosen port to the port file so the add-in can discover it during JuliaLaunch.

Closes any server already started by a previous call in this session first - otherwise, calling
this (or `serve_xl`) more than once would leave each earlier listener still running, each holding
its own port open indefinitely.
"""
function start_server(start::Int=2700)
    _server[] !== nothing && close(_server[])
    _server_generation[] += 1
    # A secret for this session, written to the port file (in the user's own temp folder) for
    # Excel to read and send with every request - see _reject_request.
    session_token[] = bytes2hex(rand(RandomDevice(), UInt8, 16))
    # And one Julia sends back, so Excel knows a reply is from this session: once Julia exits,
    # its port is free for any program on the machine - any user's, on a shared machine - to
    # listen on, and Excel would otherwise send it calls and show its replies. The session
    # token can't help there: it proves Excel to Julia, not Julia to Excel.
    server_token[] = bytes2hex(rand(RandomDevice(), UInt8, 16))
    port = start
    while true
        try
            bound_port = port
            # HTTP.jl 2 caps request bodies at 64 MiB by default - about 4.2 million Doubles in
            # the "V" format - and an over-size request then fails as if Julia weren't there.
            # max_body_bytes=0 removes the cap. (HTTP.jl 1, also allowed by [compat], has no cap.)
            serve_kwargs = pkgversion(HTTP) >= v"2" ? (; max_body_bytes=0) : (;)
            _server[] = HTTP.serve!("127.0.0.1", port; serve_kwargs...) do req
                rejection = _reject_request(req, bound_port)
                rejection === nothing || return rejection
                # /ping has no side effects: Excel uses it to check that the Julia on a port is
                # alive and serving it, without disturbing last_question/last_answer.
                req.target == "/ping" && return _text_response("CallFromExcel")

                t_received = _timing_now()
                _call_timing[] = ""
                # A call container in the binary wire format (binary.jl, PROTOTYPE) stays bytes.
                bytes = _body_bytes(req.body)
                body = req.target in ("/call", "/callkw") && is_call_container(bytes) ? bytes : String(req.body)
                t_body = _timing_now()
                # No default endpoint: the add-in always names one, so anything else is a bug worth
                # reporting rather than guessing.
                # invokelatest: so a request sees functions defined by earlier requests. HTTP.jl 2
                # handles a kept-alive connection's requests in one long-running task, whose world
                # age would otherwise stay at that connection's start - JuliaEval("f(x)=2x") then
                # JuliaCall("f", 1) failed with a MethodError. (HTTP.jl 1 happened not to need it.)
                # An error here (srv_*_inner report their own) is answered as a 500 carrying the
                # server token, so Excel shows it - rather than HTTP.jl's own 500, without the
                # token, which Excel would take for "Julia not running".
                try
                    result = req.target == "/eval" ? Base.invokelatest(srv_eval_inner, body) :
                             req.target == "/call" ? Base.invokelatest(srv_call_inner, body) :
                             req.target == "/callkw" ? Base.invokelatest(srv_call_inner, body; named_args=true) :
                             return HTTP.Response(404, ["X-CallFromExcel-Server" => server_token[]],
                                                  "Unknown CallFromExcel endpoint $(req.target)")
                    timing = string("body=", _timing_ms(t_received, t_body), " ", _call_timing[],
                                    " handler=", _timing_ms(t_received, _timing_now()))
                    (sizeof(body) > _IDLE_GC_BYTES || sizeof(result) > _IDLE_GC_BYTES) && _schedule_idle_gc()
                    result isa Vector{UInt8} ? _binary_response(result, timing) : _text_response(result, timing)
                catch e
                    HTTP.Response(500, ["X-CallFromExcel-Server" => server_token[]], sprint(showerror, e))
                end
            end
            break
        catch
            port += 1
            port > start + 100 && rethrow()
        end
    end
    warm_up(port)
    mkpath(comms_folder())
    # Port, session token, and this package's version, which the Excel add-in checks against
    # its own (JuliaPort.CheckVersion) - the two must match, and since installing the package
    # doesn't install the add-in, they can drift apart. Then the project folder, and "WSL" if
    # this isn't Julia on Windows (Excel only talks to that or to Julia under WSL), which the
    # add-in's mismatch message uses to say how to start Julia to fix it. Then Julia's own
    # version, for the add-in's About dialog, and the server token (see above).
    open(portfile(), "w") do f
        write(f, string(port, "\n", session_token[], "\n", pkgversion(@__MODULE__), "\n",
            project_folder(Base.active_project(), Base.load_path_expand("@v#.#"), temporary_project()), "\n",
            Sys.iswindows() ? "" : "WSL", "\n", VERSION, "\n", server_token[]))
    end
    # When Julia exits normally, delete the port file, so Excel finds no session rather than
    # trying the freed port. (Not after a crash or a killed process: the server token covers
    # those.) Once per session; it deletes whichever port file is current then, if still ours.
    if !_atexit_registered[]
        _atexit_registered[] = true
        # A zero-argument function: atexit passes the exit code to one that takes an argument.
        atexit(() -> _remove_portfile())
    end
    xlport[] = port
    settitle()
    println("CallFromExcel HTTP server listening on port $port")
    _watch_excel(getxlpid(), portfile())
    nothing
end

"""
    _remove_portfile(file=portfile())
Deletes this session's port file, if it is still this session's (its token is this session's) -
not one a later session for the same Excel has written since, or, when Excel has closed, one
for a new Excel that Windows has given the same process id. Run when Julia exits (see
`start_server`), and by `_watch_excel`.
"""
function _remove_portfile(file=nothing)
    try
        if file === nothing
            (xlpid[] == 0 || commsfolder[] == "") && return nothing
            file = portfile()
        end
        isfile(file) || return nothing
        lines = readlines(file)
        length(lines) >= 2 && lines[2] == session_token[] && rm(file; force=true)
    catch
    end
    nothing
end

"""
    _watch_excel(pid, portfile)
Stops the server, and deletes its port file, when Excel process `pid` exits - normally or by a
crash. Otherwise the session would go on serving a closed Excel, and since Windows reuses process
ids, a later Excel given the same id would find the port file, with its valid token, and silently
connect to this session and its leftover state. The REPL stays open, so nothing in it is lost.

Holds a handle to the process (`OpenProcess`, `SYNCHRONIZE` access), rather than re-checking the
id, so it can't be fooled by id reuse; a background task asks every few seconds whether that
process has finished (`WaitForSingleObject` with no wait). Does nothing if the process can't be
opened (e.g. no such process, as with the made-up pids in the tests), or under WSL, where Julia
can't open a Windows process.
"""
function _watch_excel(pid::Integer, portfile::AbstractString)
    Sys.iswindows() || return nothing
    SYNCHRONIZE = 0x00100000
    handle = ccall((:OpenProcess, "kernel32"), stdcall, Ptr{Cvoid}, (UInt32, Int32, UInt32), SYNCHRONIZE, 0, pid)
    handle == C_NULL && return nothing
    generation = _server_generation[]
    @async try
        while _server_generation[] == generation
            sleep(_watch_interval[])
            _server_generation[] == generation || break
            WAIT_OBJECT_0 = 0x00000000
            if ccall((:WaitForSingleObject, "kernel32"), stdcall, UInt32, (Ptr{Cvoid}, UInt32), handle, 0) == WAIT_OBJECT_0
                _excel_closed[] = true   # for the title, which stop_server sets
                stop_server()
                _remove_portfile(portfile)
                # On a line of its own: the REPL is usually showing its prompt.
                println("\nExcel (process id $pid) has closed, so this session has stopped serving it.")
                break
            end
        end
    finally
        ccall((:CloseHandle, "kernel32"), stdcall, Int32, (Ptr{Cvoid},), handle)
    end
    nothing
end

# The explicit Content-Length matters for performance, not just correctness: without it, HTTP.jl
# falls back to chunked transfer-encoding, which clients reassemble less efficiently.
# X-CallFromExcel-Server proves to Excel that the reply is from this session (see start_server).
# Only replies to requests that passed _reject_request carry it - so only to a caller that
# already has the session token - else anyone could ask for it and later pose as this session.
# X-CallFromExcel-Exposed is exposed_version() after the request ran, so the add-in registers
# functions after a JuliaEval or JuliaInclude only when it changed, without asking; and
# X-CallFromExcel-Handles the number of objects stored for handles, which the add-in's log of
# handle events (JuliaHandleInfo("events")) shows after each create and release.
_text_response(s::String, timing::String="") = HTTP.Response(200, ["Content-Type" => "text/plain; charset=utf-8",
    "Content-Length" => string(ncodeunits(s)), "X-CallFromExcel-Server" => server_token[],
    "X-CallFromExcel-Exposed" => exposed_version(), "X-CallFromExcel-Handles" => string(handle_count()),
    "X-CallFromExcel-Timing" => timing], s)

# After a call that moved a lot of data (PROTOTYPE, experimental branch): a young-generation
# collection a moment later, normally once the reply has been sent and Excel is busy showing it,
# rather than during the next call. Measured on 10M strings: decoding them then took a steady
# ~0.1 s instead of 0.1-1.2 s, as the next decode no longer pays for collecting this call's
# garbage, and reuses the freed memory rather than needing fresh pages from Windows (~0.85 s for
# 10M strings); the collection itself took ~0.14 s. One pending at a time.
const _IDLE_GC_BYTES = 16 * 2^20
const _idle_gc_pending = Threads.Atomic{Bool}(false)
# :young (GC.gc(false)), :full (GC.gc(true)) or :off - for comparing them (bench/Run-ExcelBench.ps1
# sets it through JuliaEval).
const _idle_gc_mode = Ref(:young)
function _schedule_idle_gc()
    _idle_gc_mode[] === :off && return
    Threads.atomic_xchg!(_idle_gc_pending, true) && return
    Threads.@spawn begin
        try
            sleep(0.25)
            GC.gc(_idle_gc_mode[] === :full)
        finally
            _idle_gc_pending[] = false
        end
    end
    nothing
end

# A request's body as bytes: HTTP.jl 1 gives a Vector{UInt8}, HTTP.jl 2 a BytesBody holding one.
_body_bytes(b::Vector{UInt8}) = b
_body_bytes(b::AbstractVector{UInt8}) = Vector{UInt8}(b)
_body_bytes(b) = _body_bytes(b.data)

# A reply in the binary wire format (binary.jl, PROTOTYPE), with the same headers.
_binary_response(b::Vector{UInt8}, timing::String="") = HTTP.Response(200, ["Content-Type" => "application/octet-stream",
    "Content-Length" => string(length(b)), "X-CallFromExcel-Server" => server_token[],
    "X-CallFromExcel-Exposed" => exposed_version(), "X-CallFromExcel-Handles" => string(handle_count()),
    "X-CallFromExcel-Timing" => timing], b)

"""
    warm_up(port)
Sends the new server a `/ping` and waits for the answer, before `start_server` writes the port
file that tells Excel the server is ready. The first request compiles the request-handling code,
which took over 2 seconds on one machine (a fresh install, with HTTP.jl 1): longer than the
add-in waits for its own first `/ping`, so it gave up, and Julia then printed an alarming
`IOError: write: operation canceled` when its answer found the connection closed. Done here,
that compilation happens before Excel is waiting. Any failure is ignored: this only saves time.
"""
function warm_up(port::Integer)
    try
        sock = Sockets.connect("127.0.0.1", port)
        try
            write(sock, "POST /ping HTTP/1.1\r\nHost: 127.0.0.1\r\nX-CallFromExcel-Token: $(session_token[])\r\n" *
                        "Content-Length: 0\r\nConnection: close\r\n\r\n")
            readline(sock)   # the status line: the request has been handled
        finally
            close(sock)
        end
    catch
    end
    nothing
end

"""
    _reject_request(req, port) -> Union{HTTP.Response,Nothing}
Returns an error response for a request that must not be served, or `nothing` to serve it.

- Only POST is accepted.
- A request carrying an `Origin` header comes from a web page (browsers add one to every
  cross-origin POST; Excel's add-in never sends one). Without this check, any web page open in a
  browser could POST code to /eval, since a text/plain POST needs no CORS preflight.
- The `Host` header must name this machine's loopback address, which defeats DNS rebinding.
- The `X-CallFromExcel-Token` header must equal this session's token, which only the user's own
  Excel can read (from the port file in the user's temp folder). This stops other local
  processes, including other users' on a shared machine, and it means an Excel whose own Julia
  has gone away never silently talks to another Excel's Julia that has since taken over the same
  port: that Excel's port file holds a different token. Excel treats this 409 as "Julia not
  reachable".
"""
function _reject_request(req, port::Integer)
    req.method == "POST" || return HTTP.Response(405, "CallFromExcel accepts only POST requests")
    HTTP.hasheader(req, "Origin") &&
        return HTTP.Response(403, "CallFromExcel does not accept requests from web pages")
    HTTP.header(req, "Host") in ("127.0.0.1", "127.0.0.1:$port", "localhost", "localhost:$port") ||
        return HTTP.Response(403, "CallFromExcel accepts only requests addressed to 127.0.0.1")
    _tokens_equal(HTTP.header(req, "X-CallFromExcel-Token"), session_token[]) ||
        return HTTP.Response(409, "Request refused: not from the Excel session this Julia serves")
    nothing
end

# Constant-time comparison, so response timing reveals nothing about the token.
function _tokens_equal(a::AbstractString, b::AbstractString)
    x, y = codeunits(a), codeunits(b)
    (isempty(y) || length(x) != length(y)) && return false
    diff = 0x00
    for i in eachindex(x, y)
        diff |= xor(x[i], y[i])
    end
    diff == 0x00
end

"""
    stop_server()
Stops this Julia session's HTTP server, if one is running, so it no longer responds to
`JuliaCall`/`JuliaEval` requests from Excel. No-op if no server is currently running.

Also clears the port from this session's window title (via `settitle`) - otherwise the title would
keep claiming a port this session no longer serves, which could wrongly look like a match for
whichever port a *different* session (e.g. one started with `serve_xl`) happens to pick up next.

Leaves the port file on disk untouched, so Excel will still try the now-dead port on its next
request - and get a clean "no connection" error rather than reaching this session again.
"""
function stop_server()
    _server_generation[] += 1   # so _watch_excel's task stands down
    if _server[] !== nothing
        close(_server[])
        _server[] = nothing
        xlport[] = 0
        settitle()
    end
    nothing
end

"""
    server_status()
Returns a `NamedTuple` `(running, pid, port, display_results)` describing this Julia session's HTTP
server: `running` is `true` if a server is currently listening; `pid` is the Excel process id it's
set up to serve (0 if `setxlpid` has never been called), regardless of whether the server is
currently running; `port` is the port it's listening on, or 0 if not running; `display_results` is
the current setting of `display_results()`.
"""
function server_status()
    running = _server[] !== nothing && isopen(_server[])
    (running=running, pid=xlpid[], port=running ? xlport[] : 0, display_results=display_results())
end

"""
    setvar(name::String, arg)
Set a variable in global scope. Called by the add-in's JuliaSetVar (via the /call endpoint).
"""
function setvar(name::String, arg)

    if Base.isidentifier(name)
        # Assign the value itself, not its printed form re-parsed as source code, which
        # fails for strings ("hello" would become the variable name hello) and for values
        # with no parseable repr, such as ExcelError.
        Core.eval(Main, Expr(:global, Expr(:(=), Symbol(name), QuoteNode(arg))))

        thesize = ()
        thetype = typeof(arg)
        try
            thesize = size(arg)
        catch
        end

        numdims = length(thesize)
        if numdims == 0
            sizedesc = ""
        elseif numdims == 1
            sizedesc = "$(thesize[1])-element "
        elseif numdims > 1
            sizedesc = join(thesize, "x") * " "
        end
        "Set global variable `$name` to $sizedesc$thetype"

    else
        throw(ArgumentError("`$name` is not an allowed variable name in Julia"))
    end
end

"""
    set_console_icon()

Give this Julia session's console window the icon embedded in `julia.exe`, in its title bar
and taskbar button. Was called by the start-up script `JuliaLaunch` writes, which runs Julia in
the classic console window (conhost); that shows its own generic icon otherwise. The add-in now
sets the icon itself, as soon as the window appears; this is kept because add-ins up to 0.1.2
call it before checking the package's version, so without it they'd fail with an
`UndefVarError` rather than the version-mismatch message. Does nothing except on Windows.
Under Windows Terminal, `GetConsoleWindow` returns a hidden stand-in window, so this has no
visible effect there.
"""
function set_console_icon()
    Sys.iswindows() || return nothing
    hwnd = ccall((:GetConsoleWindow, "kernel32"), stdcall, Ptr{Cvoid}, ())
    hwnd == C_NULL && return nothing
    large, small = Ref{Ptr{Cvoid}}(C_NULL), Ref{Ptr{Cvoid}}(C_NULL)
    n = ccall((:ExtractIconExW, "shell32"), stdcall, UInt32,
              (Cwstring, Cint, Ref{Ptr{Cvoid}}, Ref{Ptr{Cvoid}}, UInt32),
              joinpath(Sys.BINDIR, "julia.exe"), 0, large, small, 1)
    n == 0 && return nothing
    WM_SETICON, ICON_SMALL, ICON_BIG = 0x0080, 0, 1
    for (kind, icon) in ((ICON_SMALL, small[]), (ICON_BIG, large[]))
        icon == C_NULL || ccall((:SendMessageW, "user32"), stdcall, Int,
                                (Ptr{Cvoid}, UInt32, UInt, Ptr{Cvoid}), hwnd, WM_SETICON, kind, icon)
    end
    nothing
end

# https://docs.microsoft.com/en-us/windows/terminal/tutorials/tab-title
function settitle()
    # Any other OS by its kernel name (e.g. "Darwin" on macOS), so the tests run there too.
    os = Sys.islinux() ? "Linux" : Sys.iswindows() ? "Windows" : string(Sys.KERNEL)

    # Once that Excel has closed, no longer "serving Excel PID ...": the add-in finds its Julia
    # window by that text, so a later Excel given the same process id mustn't take this for its own.
    if _excel_closed[]
        print("\033]0;Julia $VERSION on $os - Excel PID $(getxlpid()) has closed\a")
        return
    end
    portpart = xlport[] == 0 ? "" : ", port $(xlport[])"
    print("\033]0;Julia $VERSION on $os serving Excel PID $(getxlpid())$portpart\a")
end

"""
    truncate(x::String, maxlength::Int)
Abbreviate a string to show only `maxlength` characters.
"""
function truncate(x::String, maxlength::Int)
    if (length(x)) > maxlength
        first(x, maxlength ÷ 2) * " … " * last(x, maxlength - (maxlength ÷ 2) - 1)
    else
        x
    end
end
