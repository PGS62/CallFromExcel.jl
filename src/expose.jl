#=
Named worksheet functions: see "Your own worksheet functions" in the documentation.

expose_to_excel (and @excel) records a Julia function to be registered in Excel under its own name, by default
"jl." followed by the Julia name. The add-in fetches the list with exposed_functions and
registers each as a worksheet function that forwards its arguments to _call_exposed (or, with
handle=true, to handle_create_exposed).
=#

# Excel name => (f, julia, description, argnames, argdescriptions, fulldescription,
# fullargdescriptions, nrequired, bcast, handle, volatile)
const _exposed = Dict{String,Any}()

# Separates the arguments' names, and their descriptions, in one string for the add-in.
const _ARGSEP = "\x1f"

# Counts functions exposed by expose_to_excel or @excel. The add-in compares exposed_version()
# with the version it last registered - after JuliaLaunch, JuliaInclude and JuliaEval (whose
# replies carry it, see _text_response), and from the Register Functions button - and registers
# again if it differs.
const _exposed_count = Ref(0)

"""
    exposed_version()

For the add-in: `"<session>#<count>"`, which changes whenever `expose_to_excel` is called. The session
tag (as in handles) tells a relaunched Julia apart, whose count could match the old one's.
"""
exposed_version() = _session_tag() * "#" * string(_exposed_count[])

"""
    expose_to_excel(fn_name; name=nothing, nargs=nothing, method=nothing, description="", argdescriptions=String[], broadcast=false, handle=false, volatile=false)
    expose_to_excel(f::Function; ...)

Make a Julia function, named by `fn_name` (evaluated in `Main`) or given itself,
callable from Excel as a worksheet function, by default `jl.<its name>`. Returns the Excel
name and the method it follows, such as `"jl.bitstring follows bitstring(x::T) where T @
Base intfuncs.jl:1095, chosen from 2 methods"` - shown in the cell when called with
`JuliaEval`; "chosen from" marks a guess (see below), and "; broadcasts x, ..." lists the
arguments that broadcast, if any (see Broadcasting). The add-in registers exposed functions after `JuliaLaunch`, `JuliaInclude` and
`JuliaEval`, and when the ribbon's Register Functions button is clicked (for functions
exposed from the REPL). [`@excel`](@ref) does the same for the method it's attached to.

# Which method

Whichever method is called is chosen by Julia's dispatch, from the arguments Excel passes;
but Excel shows one method's arguments, names and description, needs to know which
arguments may be left out, and `broadcast=true` goes by its declared argument types. When a
function has several methods, `expose_to_excel` makes an informed guess - preferring
methods that can take what a worksheet passes, then the most general - and says which
method it chose (in what it returns, and in the REPL), unless told:

- `method=m`: the method `m` itself. The surest way is to ask `which` for the method that
  values from Excel will reach: numbers arrive as `Float64`, text as `String`, a column
  as a `Vector` and a row or block as a `Matrix` (see Marshalling in the documentation),
  so `expose_to_excel(quantile; method=which(quantile, (Vector{Float64}, Float64)))`
  follows the method that `=jl.quantile(A1:A100, 0.95)` calls.
- `nargs=n`: the method with `n` positional arguments, counting those with default values,
  the best by the same guess if there are several. `expose_to_excel(eigvals; nargs=1)`
  gives `eigvals(A)`.

Use `method` when the guess is wrong (the tooltip shows unexpected argument names), and in
files included at every start-up, where a package update adding methods could change the
guess.

Trailing arguments are optional in Excel when a method without them takes the same first
arguments, by name: those with default values (`f(a, b=2)`), and those of a method such as
`cond(x)` alongside `cond(x, p)`. Left out at the end of a call, they aren't passed, and
Julia calls the method that takes the arguments given.

```julia
expose_to_excel(bitstring)                       # =jl.bitstring(0.1)
expose_to_excel(LinearAlgebra.eigvals; nargs=1)  # =jl.eigvals(A1:C3)
expose_to_excel(evalpoly; broadcast=true)        # =jl.evalpoly(A1:A20, B1:B3), a column
```

Descriptions, shown by Excel's Function Wizard and IntelliSense, come from the function's
docstring unless given: the text after the signature, up to the first heading, describes the
function, and an `# Arguments` list (``- `name`: description``) its arguments.
IntelliSense's tooltip shows them in full, keeping paragraphs and list items but leaving out
code blocks, admonitions and footnotes, with simple LaTeX maths as plain text; the Function Wizard, limited by Excel to 255 characters, shows the first
paragraph of the description, and each argument's description, shortened to fit.
`argdescriptions` replaces the docstring's, position by position, where not empty.

# Broadcasting

A range arrives as it does with `JuliaCall` (a column as a vector, a row or a block as a
matrix), and by default the function receives it whole. A range given to a *broadcasting*
argument is instead broadcast over, as `f.(...)` would, so a
function written for single values works on ranges, with one call from Excel. Other
arguments are passed whole to every call. Which arguments broadcast:

- `broadcast=false` (the default): none.
- `broadcast=true`: all, except any declared with an array type, such as `c::AbstractVector`
  or `m::Matrix{Float64}`, which are passed whole.
- `broadcast=(:a, :b)`, or `broadcast=:a` for one: those named.

Ranges broadcast together must have the same number of rows, or one of them a single row
(and likewise columns); a column against a row gives a table, as in Excel.

# Handles

With `handle=true`, the Excel function returns a handle to the result, which stays in
Julia, as `JuliaCallHandle` does: for a fitted model, a large matrix or anything else that
belongs in Julia rather than on the sheet. The same arguments give the same object, built
once. With broadcasting, the handle is to the whole broadcast result. The description shown
in Excel ends "Returns a handle."

# Volatile functions

With `volatile=true`, Excel recalculates the function at every calculation, as it does
`NOW` and `RAND`, rather than only when its arguments change: for a function that reads
something Excel can't see, such as a Julia global set by `JuliaSetVar` or `JuliaEval`, a
file, a database, the clock or a random number generator. Use it sparingly: every
calculation calls Julia for every cell using the function, and recalculates the cells that
depend on them. `volatile=true` can't be combined with `handle=true`, since a handle keeps
its object while the arguments are unchanged.
"""
function expose_to_excel(fn_name::AbstractString; nargs=nothing, method=nothing, kwargs...)
    f = Main.eval(Meta.parse(fn_name))
    _expose_chosen(f, String(fn_name), nargs, method; kwargs...)
end

function expose_to_excel(f::Function; nargs=nothing, method=nothing, kwargs...)
    _expose_chosen(f, string(nameof(f)), nargs, method; kwargs...)
end

function _expose_chosen(f, julia_name, nargs, method; kwargs...)
    m = _pick_method(f, julia_name, nargs, method)
    excel_name = _expose(f, julia_name, m, _nrequired(f, m); kwargs...)
    # Which method was chosen decides the argument names, the help and what broadcast=true
    # broadcasts, so say which, in what's returned - shown in the cell when called by
    # JuliaEval - and whether it was a guess: one of several methods, not counting shorter
    # methods that only make its trailing arguments optional, as defaults do.
    names = Base.method_argnames(m)[2:end]
    prefix(o) = o.nargs < m.nargs &&Base.method_argnames(o)[2:end] == names[1:o.nargs-1]
    nchoices = count(o -> !o.isva && (o === m || !prefix(o)), methods(f))
    # Said in the REPL too, for a call made there, with advice too long for a cell.
    follows = "$excel_name follows $(_method_text(m))"
    if method === nothing && nchoices > 1
        follows *= ", chosen from $nchoices methods"
        @info "$follows of $julia_name. Choose another with `method=which($julia_name, (types...))` or `nargs=`."
    end
    # Which arguments broadcast, as broadcast=true goes by the method's declared types: two
    # cells that differ only in broadcasting would otherwise read the same.
    e = _exposed[excel_name]
    any(e.bcast) && (follows *= "; broadcasts " * join(e.argnames[e.bcast], ", "))
    follows
end

function _expose(f, julia_name::String, m::Method, nrequired::Int; name=nothing, description::AbstractString="",
                 argdescriptions=String[], broadcast=false, handle::Bool=false, volatile::Bool=false)
    # A handle keeps its object while the arguments are unchanged, so volatility would do
    # nothing - or, if it rebuilt the object, set off the add-in's recalculation loop.
    handle && volatile && throw(ArgumentError("`volatile=true` can't be combined with `handle=true`: a handle keeps its object while the arguments are unchanged, so recalculating it at every calculation would do nothing."))
    # An argument with no name (f(::Int, y)) is called #unused# by Julia, or for some methods
    # (LinearAlgebra.norm's first) has an empty name: arg1, arg2... instead.
    argnames = [isempty(string(a)) || startswith(string(a), "#") ? "arg$k" : string(a)
                for (k, a) in enumerate(Base.method_argnames(m)[2:end])]
    excel_name = name === nothing ? "jl." * julia_name : String(name)
    _check_excel_name(excel_name, name === nothing)

    types = _declared_types(m)
    bcast = if broadcast === false
        fill(false, length(argnames))
    elseif broadcast === true
        # An argument declared as an array can't take one element of a range.
        [!(T <: AbstractArray) for T in types]
    else
        listed = broadcast isa Symbol || broadcast isa AbstractString ? [String(broadcast)] :
                 string.(collect(broadcast))
        for a in listed
            a in argnames || throw(ArgumentError("`broadcast` names `$a`, which isn't an argument of $julia_name ($(join(argnames, ", ")))."))
        end
        [a in listed for a in argnames]
    end

    # Each description twice: shortened to Excel's limit, for registration (the Insert Function
    # dialog), and in full, for IntelliSense's tooltip, which the add-in gives it in an XML file.
    doc = _docstring(f, m)
    desc, fulldesc = isempty(description) ? (_doc_description(doc), _doc_full_description(doc)) :
                     (String(description), String(description))
    if handle
        # Kept within Excel's limit, and the note kept whole, however long the description.
        note = "Returns a handle."
        desc = isempty(desc) ? note : _fit(desc, 253 - length(note) - 1) * " " * note
        fulldesc = isempty(fulldesc) ? note : fulldesc * "\n\n" * note
    end
    docargs = _doc_arguments(doc)
    argdescs = map(enumerate(argnames)) do (k, a)
        d, full = if k <= length(argdescriptions) && !isempty(argdescriptions[k])
            String(argdescriptions[k]), String(argdescriptions[k])
        else
            raw = get(docargs, a, "")
            _plain(raw), _plain_paragraphs(raw)
        end
        if k > nrequired && !startswith(lowercase(d), "optional")
            d = rstrip("Optional. " * uppercasefirst(d))
            full = rstrip("Optional. " * uppercasefirst(full))
        end
        _fit(d), String(full)
    end
    _exposed[excel_name] = (f=f, julia=julia_name, description=_fit(desc), argnames=argnames,
        argdescriptions=first.(argdescs), fulldescription=fulldesc, fullargdescriptions=last.(argdescs),
        nrequired=nrequired, bcast=bcast, handle=handle, volatile=volatile)
    _exposed_count[] += 1
    excel_name
end

# What a worksheet can pass Julia: single values, and ranges as vectors (columns) or matrices,
# typed when their values all have one type, else of Any. (A handle can pass any object.)
const _XL_TYPES = (Float64, String, Bool, Missing, ExcelError,
                   Vector{Float64}, Matrix{Float64}, Vector{String}, Matrix{String},
                   Vector{Bool}, Matrix{Bool}, Vector{Any}, Matrix{Any})

# The method Excel's function follows: `method` if given; else, among the non-varargs
# methods with `nargs` positional arguments (if not given, the most any has), the best by
# _method_score.
function _pick_method(f, julia_name, nargs, method)
    ms = collect(methods(f))
    isempty(ms) && throw(ArgumentError("`$julia_name` has no methods."))
    if method !== nothing
        nargs === nothing || throw(ArgumentError("Give `nargs` or `method`, not both."))
        method isa Method || throw(ArgumentError("`method` must be a Method, such as `which($julia_name, (AbstractMatrix,))` returns, not $(repr(method))."))
        any(m -> m === method, ms) || throw(ArgumentError("`method` isn't a method of $julia_name: $method."))
        return method
    end
    fixed = filter(m -> !m.isva, ms)
    if nargs === nothing
        isempty(fixed) && return ms[argmax([m.nargs for m in ms])]
        # The most arguments of a method a worksheet can call, if any: eigvals(A, B), not
        # eigvals(A::SymTridiagonal, vl, vu).
        reachable = filter(m -> _reachable(f, m), fixed)
        nargs = maximum(m.nargs - 1 for m in (isempty(reachable) ? fixed : reachable))
    end
    candidates = filter(m -> m.nargs - 1 == nargs, fixed)
    if isempty(candidates)
        counts = sort(unique(m.nargs - 1 for m in fixed))
        has = isempty(counts) ? "only varargs methods" :
              "methods with $(join(counts, ", ", " or ")) positional arguments"
        throw(ArgumentError("$julia_name has no method with $nargs positional arguments (not counting varargs methods); it has $has."))
    end
    candidates[argmax([_method_score(f, m, candidates) for m in candidates])]
end

# Ranks methods with the same number of arguments, best highest, compared in order:
# 1. Whether every argument can take something a worksheet passes (bitstring(x) before
#    bitstring(B::BitArray), eigvals(A::AbstractMatrix) before eigvals(A::Bidiagonal)).
# 2. The most general: the one whose signature most others' fall within.
# 3. Taking ranges of numbers in every argument (rank(A::AbstractMatrix) before
#    rank(x::Union{Number,AbstractVector})), then numbers.
# Ties go to the first.
function _method_score(f, m::Method, candidates)
    takes(T) = Tuple{typeof(f), ntuple(_ -> T, m.nargs - 1)...} <: m.sig
    (_reachable(f, m), count(o -> o !== m && o.sig <: m.sig, candidates), takes(Matrix{Float64}), takes(Float64))
end

# Whether each of m's arguments can take something a worksheet passes.
function _reachable(f, m::Method)
    n = m.nargs - 1
    at(k, T) = Tuple{typeof(f), ntuple(i -> i == k ? T : Any, n)...}
    all(k -> any(T -> typeintersect(m.sig, at(k, T)) !== Union{}, _XL_TYPES), 1:n)
end

# A method as the REPL shows it, but with just the file's name: "f(x) @ Base math.jl:94".
_method_text(m::Method) = "$(first(split(string(m), " @ "))) @ $(m.module) $(basename(string(m.file))):$(m.line)"

# How many of m's arguments Excel requires: the fewest any non-varargs method takes whose
# arguments are named as m's first ones are. So f(a, b=2) has one, as do f(A, vl, vu) and
# f(A) (dispatch picks the method when called), but not quantile(f, v, p) and quantile(v, p),
# whose first arguments differ in meaning. Defaults count as such methods: Julia generates
# f(a) for f(a, b=2).
function _nrequired(f, m::Method)
    names = Base.method_argnames(m)[2:end]
    nrequired = length(names)
    for other in methods(f)
        n = other.nargs - 1
        if !other.isva && n < nrequired && Base.method_argnames(other)[2:end] == names[1:n]
            nrequired = n
        end
    end
    nrequired
end

# The declared type of each of m's arguments: a type parameter's bound (x::T where
# T<:AbstractVector gives AbstractVector), and Any for varargs.
function _declared_types(m::Method)
    sig = Base.unwrap_unionall(m.sig)
    map(sig.parameters[2:end]) do T
        T isa TypeVar ? T.ub : T isa Core.TypeofVararg ? Any : T
    end
end

"""
    @excel [name="..."] [description="..."] [argdescriptions=[...]] [broadcast=...] [handle=...] [volatile=...] function f(...) ... end

Define a function and make it callable from Excel, as `jl.f` by default, following the
method defined here, whatever other methods `f` has. Options are as for
[`expose_to_excel`](@ref), e.g. `@excel broadcast=true f(x, y) = ...`. A docstring goes
before `@excel`, as before the function.

```julia
\"\"\"
    birthday(people, days=365)

The probability that, in a group of people, at least two share a birthday.

# Arguments
- `people`: the number of people in the group.
- `days`: the number of days in the year.
\"\"\"
@excel broadcast=true function birthday(people, days=365)
    1 - prod((days - k) / days for k in 0:people-1)
end
```
"""
macro excel(exprs...)
    isempty(exprs) && throw(ArgumentError("@excel needs a function definition."))
    def = exprs[end]
    kw = map(exprs[1:end-1]) do o
        (o isa Expr && o.head === :(=) && o.args[1] in (:name, :description, :argdescriptions, :broadcast, :handle, :volatile)) ||
            throw(ArgumentError("@excel's options are name=..., description=..., argdescriptions=..., broadcast=..., handle=... and volatile=...; not `$o`."))
        Expr(:kw, o.args[1], esc(o.args[2]))
    end
    fname, argnames, nrequired = _def_signature(def)
    quote
        $_methods_before[] = $_methods_now($__module__, $(QuoteNode(fname)))
        Base.@__doc__ $(esc(def))
        $_expose_defined($(esc(fname)), $(string(fname)), $argnames, $nrequired; $(kw...))
    end
end

# The methods the function had before @excel's definition, so that _expose_defined can
# tell which method the definition made. Kept here, not in a variable of the macro's
# expansion, which at top level would be a global of the user's module.
const _methods_before = Ref(Method[])

_methods_now(mod::Module, name::Symbol) = isdefined(mod, name) ? collect(methods(getfield(mod, name))) : Method[]
_methods_now(::Module, _) = Method[]                  # a qualified name: Base.f(...) = ...

# The function name, positional argument names (nothing for an argument with no name,
# f(::Int)) and number of arguments without default values of a definition.
function _def_signature(def)
    ok = def isa Expr && def.head in (:function, :(=)) && def.args[1] isa Expr
    call = ok ? def.args[1] : nothing
    while call isa Expr && call.head in (:where, :(::))
        call = call.args[1]
    end
    (call isa Expr && call.head === :call) ||
        throw(ArgumentError("@excel must be followed by a function definition, as in `@excel f(x) = 2x`."))
    argname(p) = p isa Symbol ? p :
                 p.head === :(::) ? (length(p.args) == 1 ? nothing : argname(p.args[1])) :
                 p.head in (:kw, :...) ? argname(p.args[1]) : nothing
    params = filter(p -> !(p isa Expr && p.head === :parameters), call.args[2:end])
    firstdefault = findfirst(p -> p isa Expr && p.head === :kw, params)
    call.args[1], [argname(p) for p in params], something(firstdefault, length(params) + 1) - 1
end

# Exposes the method of f just defined by @excel: among the methods that weren't there
# before (the definition's own, and those its default values generate), the one with the
# definition's argument names. Not judged by file and line, which all code from JuliaEval
# shares (none:1).
function _expose_defined(f, julia_name, argnames, nrequired; kwargs...)
    before = _methods_before[]
    _methods_before[] = Method[]
    matches(m) = m.nargs - 1 == length(argnames) &&
        all(a === nothing || a === b for (a, b) in zip(argnames, Base.method_argnames(m)[2:end]))
    ms = filter(m -> matches(m) && !any(b -> b === m, before), collect(methods(f)))
    length(ms) == 1 || throw(ArgumentError("@excel couldn't tell which method of $julia_name it defined."))
    _expose(f, julia_name, only(ms), nrequired; kwargs...)
end

"""
    _call_exposed(excel_name, args...)

Calls the function exposed as `excel_name`, broadcasting as `expose_to_excel` describes. The
add-in's `=jl.f(...)` requests name this function, but `srv_call_inner` handles those itself (so
that `last_question` and the REPL show a call of `f`); this is used by `handle_create_exposed`.
"""
function _call_exposed(excel_name::String, args...)
    e = _exposed_entry(excel_name)
    xs, broadcasting = _exposed_args(excel_name, e, args)
    broadcasting ? _check_broadcast_result(excel_name, broadcast(e.f, xs...)) : e.f(xs...)
end

"""
    handle_create_exposed(excel_name, args...)

For the add-in: calls the function exposed as `excel_name` with `handle=true`, as
`_call_exposed` does, stores the result and returns its handle. Unlike `handle_create`, an
argument `";"` is just a string: exposed functions have no named arguments.
"""
handle_create_exposed(excel_name::String, args...) =
    _store_handle(Base.invokelatest(_call_exposed, excel_name, args...))

function _exposed_entry(excel_name::String)
    e = get(_exposed, excel_name, nothing)
    e === nothing && throw(ArgumentError("$excel_name isn't exposed in this Julia session. Run the code that exposes it again (with JuliaInclude, say)."))
    e
end

# The arguments as the exposed function receives them - as Excel sent them, so as JuliaCall's
# function would - and whether to broadcast: when a range reaches a broadcasting argument, every
# other argument is wrapped in Ref - so that f.(xs...) (or f(xs...) when not broadcasting) makes
# the call. The server keeps them in args_from_xl, so the REPL can repeat the call exactly.
function _exposed_args(excel_name::String, e, args)
    # Excel's registration is older than Julia's exposure, e.g. re-exposed from the REPL.
    length(args) > length(e.argnames) && throw(ArgumentError("$excel_name now takes $(length(e.argnames)) argument$(length(e.argnames) == 1 ? "" : "s") in Julia, but Excel passed $(length(args)). Click Register Functions on the Julia ribbon tab, so that Excel registers the function as it is now."))
    xs = Any[args...]
    ks = [k for k in eachindex(xs) if e.bcast[k] && xs[k] isa AbstractArray]
    isempty(ks) && return xs, false
    _check_shapes(excel_name, e.argnames, xs, ks)
    Any[k in ks ? x : Ref(x) for (k, x) in enumerate(xs)], true
end

function _check_broadcast_result(excel_name::String, result)
    any(r -> r isa AbstractArray, result) && throw(ArgumentError("$excel_name returns an array for each element of a broadcast range, which can't be shown in one range. Pass that range whole instead: leave its argument out of `broadcast`, or declare it with an array type (::AbstractArray, for example)."))
    result
end

# The exposed function's name as the REPL can use it: plain if Main sees that very function,
# otherwise qualified by its module (LinearAlgebra.det).
function _repl_name(f)
    name = nameof(f)
    isdefined(Main, name) && getfield(Main, name) === f ? string(name) : string(parentmodule(f), ".", name)
end

# Broadcasting would fail (or, in Excel, pad with #N/A): say which two arguments don't fit.
function _check_shapes(excel_name, argnames, xs, ks)
    shape(a) = join(ndims(a) == 1 ? (length(a), 1) : size(a), "x")
    for i in eachindex(ks), j in i+1:length(ks)
        a, b = xs[ks[i]], xs[ks[j]]
        for d in 1:max(ndims(a), ndims(b))
            sa, sb = size(a, d), size(b, d)
            sa == sb || sa == 1 || sb == 1 || throw(ArgumentError(
                "$excel_name: $(argnames[ks[i]]) is $(shape(a)) and $(argnames[ks[j]]) is $(shape(b)). Ranges broadcast together must have the same number of rows, or one of them a single row, and likewise columns."))
        end
    end
end

# The raw text of f's docstring - the one for method m if there are several - or "".
function _docstring(f, m)
    binding = Base.Docs.Binding(parentmodule(f), nameof(f))
    sig = Base.tuple_type_tail(m.sig)
    found = String[]
    matching = Pair{Any,String}[]
    whole = String[]
    own = String[]
    for mod in Base.Docs.modules
        meta = Base.Docs.meta(mod)
        haskey(meta, binding) || continue
        for (docsig, ds) in meta[binding].docs
            text = join(string.(ds.text))
            if docsig === Union{}
                push!(whole, text)
            elseif sig <: docsig
                push!(matching, docsig => text)
            end
            mod === binding.mod && push!(own, text)
            push!(found, text)
        end
    end
    # Of the docstrings whose signatures take m's, the most specific: some are loose, as
    # eigvals(A, B)'s, which takes eigvals(A) too.
    isempty(matching) || return last(matching[argmax([count(o -> d <: first(o), matching) for (d, _) in matching])])
    # Else the docstring for the function as a whole, which Julia records with signature
    # Union{}; else the only one from the function's own module, rather than one a package
    # adds for its own method. So shuffle gets Random's docstring, not DataFrames' for
    # shuffle(df) - Random's being for the whole function on Julia 1.13, for shuffle(rng, v)
    # on 1.10.
    length(whole) == 1 && return only(whole)
    length(own) == 1 && return only(own)
    length(found) == 1 ? only(found) : ""
end

# Markdown to one line of plain text: links keep their text, code and bold lose their marks,
# footnote references ([^1]) go, and math (``...``) becomes plain text as _plain_math gives it.
function _plain(s::AbstractString)
    s = replace(s, r"``([^`]+)``" => m -> _plain_math(m[3:end-2]))
    s = replace(s, r"\[([^\]]*)\]\([^)]*\)" => s"\1")
    s = replace(s, r"\s*,?\s*\[\^[^\]]+\]" => "")
    s = replace(s, "`" => "", "**" => "")
    # Italics, *word* or _word_, but not u*a + v*b or a_i, where a letter or digit touches
    # the mark on the outside.
    s = replace(s, r"(?<![\w*])\*([^*\s][^*]*?)\*(?![\w*])" => s"\1")
    s = replace(s, r"(?<![\w])_([^_\s][^_]*?)_(?![\w])" => s"\1")
    strip(replace(s, r"\s+" => " "))
end

# LaTeX as plain text, for the commonest commands in docstrings' math (``...``); any other
# command loses its backslash.
const _LATEX_SYMBOLS = Dict(
    "le" => "≤", "leq" => "≤", "ge" => "≥", "geq" => "≥", "ne" => "≠", "neq" => "≠",
    "cdot" => "·", "times" => "×", "pm" => "±", "infty" => "∞", "approx" => "≈",
    "ldots" => "...", "dots" => "...", "cdots" => "...", "in" => "∈", "to" => "→",
    "sum" => "Σ", "prod" => "∏", "int" => "∫", "partial" => "∂", "sqrt" => "√",
    "alpha" => "α", "beta" => "β", "gamma" => "γ", "delta" => "δ", "epsilon" => "ε",
    "varepsilon" => "ε", "theta" => "θ", "lambda" => "λ", "mu" => "μ", "pi" => "π",
    "sigma" => "σ", "tau" => "τ", "phi" => "φ", "omega" => "ω", "Gamma" => "Γ",
    "Delta" => "Δ", "Sigma" => "Σ", "Omega" => "Ω")

function _plain_math(s::AbstractString)
    # Sub- and superscripts in braces first, so they don't nest in other commands' braces:
    # x^{k-1} -> x^(k-1); a single character needs none.
    s = replace(s, r"([_^])\{([^{}]*)\}" => s"\1(\2)")
    s = replace(s, r"\\pmod\s*\{?([^}\s]*)\}?" => s"(mod \1)")
    s = replace(s, r"\\sqrt\{([^{}]*)\}" => s"√(\1)")
    s = replace(s, r"\\frac\{([^{}]*)\}\{([^{}]*)\}" => s"(\1)/(\2)")
    s = replace(s, r"\\binom\{([^{}]*)\}\{([^{}]*)\}" => s"binomial(\1, \2)")
    s = replace(s, r"\\(?:mathrm|operatorname|text|mathbf|mathit)\{([^{}]*)\}" => s"\1")
    s = replace(s, r"\\(?:left|right|,|;|!|quad)" => "")
    s = replace(s, r"\\([A-Za-z]+)" => m -> get(_LATEX_SYMBOLS, m[2:end], m[2:end]))
    s = replace(s, r"[{}]" => "")
    strip(replace(s, r"\s+" => " "))
end

# The docstring's lines, and the index of the first after its signature (indented or fenced
# code) and the blank lines after that.
function _after_signature(doc::AbstractString)
    lines = split(doc, '\n')
    i = 1
    skip_blank() = while i <= length(lines) && isempty(strip(lines[i])); i += 1; end
    skip_blank()
    if i <= length(lines) && startswith(lines[i], "```")
        i += 1
        while i <= length(lines) && !startswith(lines[i], "```"); i += 1; end
        i += 1
    else
        while i <= length(lines) && (startswith(lines[i], "    ") || startswith(lines[i], "\t")); i += 1; end
    end
    skip_blank()
    lines, i
end

# The docstring's first paragraph after its signature, for registration.
function _doc_description(doc::AbstractString)
    lines, i = _after_signature(doc)
    para = String[]
    while i <= length(lines) && !isempty(strip(lines[i])) && !startswith(lines[i], "#")
        push!(para, lines[i]); i += 1
    end
    _plain(join(para, " "))
end

# A Markdown heading, which ends the description ("# Arguments", "# Examples"...).
const _HEADING = r"^#+\s"

# The docstring's whole description, for IntelliSense: everything after its signature up to
# the first heading, as _plain_paragraphs gives it. Left out, as a tooltip can't show them
# well: fenced code blocks, admonitions (!!! note, !!! compat "Julia 1.4"...) and footnote
# definitions ([^1]: ...), each with its indented lines, and a sentence left saying only
# "see" once footnote references are gone ("For more information, see [^1], [^2].").
function _doc_full_description(doc::AbstractString)
    lines, i = _after_signature(doc)
    kept = String[]
    infence = false
    inblock = false        # in an admonition or footnote definition
    while i <= length(lines) && !(!infence && occursin(_HEADING, lines[i]))
        l = lines[i]
        i += 1
        if startswith(lstrip(l), "```")
            infence = !infence
            continue
        end
        infence && continue
        if startswith(l, "!!!") || occursin(r"^\[\^[^\]]+\]:", l)
            inblock = true
            continue
        end
        if inblock
            (isempty(strip(l)) || startswith(l, " ") || startswith(l, "\t")) && continue
            inblock = false
        end
        push!(kept, l)
    end
    text = _plain_paragraphs(join(kept, '\n'))
    paragraphs = filter(p -> !occursin(r"^(For more information, )?[Ss]ee( also)?:?\.?$", p), split(text, "\n\n"))
    join(paragraphs, "\n\n")
end

# A list item's first line: "- ", "* ", "+ ", "1. " or "1) ".
const _LIST_ITEM = r"^\s*([-*+]|[0-9]+[.)])\s"

# Markdown to plain text keeping its layout: paragraphs (separated by blank lines) stay
# separate, and each list item starts a line; other line breaks are spaces, as in Markdown.
# Each line is as _plain gives it.
function _plain_paragraphs(s::AbstractString)
    paragraphs = String[]
    for para in split(strip(s), r"\n[ \t]*\n")
        out = String[]
        for l in split(para, '\n')
            isempty(strip(l)) && continue
            if isempty(out) || occursin(_LIST_ITEM, l)
                push!(out, l)
            else
                out[end] *= " " * l
            end
        end
        isempty(out) || push!(paragraphs, join(_plain.(out), '\n'))
    end
    join(paragraphs, "\n\n")
end

# The docstring's "# Arguments" list: argument name => description, as Markdown, with its
# line breaks (an item continued on further lines, perhaps after a blank line), for _plain
# or _plain_paragraphs.
function _doc_arguments(doc::AbstractString)
    result = Dict{String,String}()
    lines = split(doc, '\n')
    start = findfirst(l -> occursin(r"^#+\s*Arguments\s*$", l), lines)
    start === nothing && return result
    item = r"^\s*[-*+]\s+`([^`:=]+)[^`]*`\s*[:\-]?\s*(.*)$"
    current = nothing
    for l in lines[start+1:end]
        if (c = match(item, l)) !== nothing
            current = String(strip(c[1]))
            result[current] = c[2]
        elseif current !== nothing && isempty(strip(l))
            result[current] *= "\n"                    # perhaps a paragraph break within the item
        elseif current !== nothing && (startswith(l, " ") || startswith(l, "\t"))
            result[current] *= "\n" * strip(l)         # an item continued on the next line
        elseif startswith(l, "#") || !isempty(strip(l))
            break                                      # the list has ended
        end
    end
    Dict(k => String(strip(v)) for (k, v) in result)
end

# Excel-DNA's limit for descriptions is 255 characters; 253 as for the add-in's own (see
# the test "Function and argument descriptions fit Excel's limit").
_fit(s::AbstractString, limit::Int=253) = length(s) <= limit ? String(s) : first(s, limit - 3) * "..."

# Excel's rules for a function name, as for a defined name: a letter, _ or \ first, then
# letters, digits, _ and . (any script's letters: jl.σ registers).
const _EXCEL_NAME = r"^[\p{L}_\\][\p{L}\p{N}_.]*$"
# Names Excel reads as a cell reference: A1 style (any column letters 1-3 long, any row - a
# little stricter than Excel, which allows XFE1), and R1C1 style (R, C, R1, C1, RC, R1C1...).
# Applied to the part before the first "." too: Excel turned =R1C1.x(1,2) into =$A$1.x(1,2),
# a data type's field, giving #FIELD! (checked 2026-11-25; XFD1.x and RC.x happened to work).
const _CELL_REFERENCE = r"^([A-Za-z]{1,3}[0-9]+|[RrCc]|[Rr][0-9]*[Cc][0-9]*|[Rr][0-9]+|[Cc][0-9]+)$"i

# Throws if Excel can't register excel_name, or if registering it would replace a function
# other than the one exposed under that name before. Called before anything is recorded.
function _check_excel_name(excel_name::String, is_default::Bool)
    how = is_default ? " Give a valid Excel name with `name=`." : ""
    if length(excel_name) > 255
        throw(ArgumentError("`$excel_name` is too long for an Excel function name (more than 255 characters).$how"))
    elseif !occursin(_EXCEL_NAME, excel_name)
        throw(ArgumentError("`$excel_name` isn't a valid Excel function name: it may contain only letters, digits, `_` and `.`, and must start with a letter, `_` or `\\`.$how"))
    elseif occursin(_CELL_REFERENCE, first(split(excel_name, '.')))
        throw(ArgumentError("`$excel_name` can't be an Excel function name: Excel would read it, or its part before the first `.`, as a cell reference."))
    elseif startswith(lowercase(excel_name), "julia")
        throw(ArgumentError("`$excel_name` can't be an Excel function name: names beginning with `Julia` are reserved for the add-in's own functions."))
    end
    for other in keys(_exposed)
        if other != excel_name && lowercase(other) == lowercase(excel_name)
            throw(ArgumentError("`$excel_name` would replace `$other` in Excel, which ignores case in function names. Give a different name with `name=`."))
        end
    end
end

"""
    exposed_functions()

The exposed functions, for the add-in: one row per function, with columns Excel name,
Julia name, description, argument names, argument descriptions (each joined by "\\x1f"),
the number of required arguments, whether it returns a handle, whether it is volatile, and
the full description and argument descriptions. The first descriptions are shortened to
Excel's limit, for registration (the Insert Function dialog); the full ones, which may have
line breaks, are for IntelliSense. `nothing` when there are none: Excel has no empty arrays,
so the add-in can't decode one.
"""
function exposed_functions()
    isempty(_exposed) && return nothing
    names = sort!(collect(keys(_exposed)))
    result = Matrix{Any}(undef, length(names), 10)
    for (i, n) in enumerate(names)
        e = _exposed[n]
        result[i, :] = [n, e.julia, e.description, join(e.argnames, _ARGSEP), join(e.argdescriptions, _ARGSEP),
                        e.nrequired, e.handle, e.volatile, e.fulldescription, join(e.fullargdescriptions, _ARGSEP)]
    end
    result
end
