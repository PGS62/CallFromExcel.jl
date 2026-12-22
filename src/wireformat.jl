#=
The CallFromExcel wire format: how values travel between the add-in (WireFormat.cs, which mirrors
this file) and Julia, in both directions - the arguments of every /call and /callkw request, and
every reply. (A /eval request is just the Julia source text, as UTF-8.)

A value is encoded as one "message", all integers little-endian:

  offset 0   4 bytes   magic "XLB2"
         4   UInt32    rank, 0 to 32 (0: a single value)
         8   Int64     nchars, the number of UTF-16 code units in the chars section
        16   Int64     nblob, the number of bytes in the blobs section
        24   Int64     dims[1..rank]
         T   UInt8     tags[1..n], one per element (T = 24 + 8 * rank; n = prod(dims), 1 for rank 0),
                       then zero bytes up to a multiple of 8
         S   UInt64    slots[1..n], one per element
         C   UInt16    chars[1..nchars]: the strings' UTF-16 code units, end to end; then zero bytes up
                       to a multiple of 8
         B   UInt8     blobs[1..nblob]: values nested in this one, each a whole message starting at a
                       multiple of 8 (or, for an integer range, three Int64s), one after another in
                       the order of the elements they belong to, filling the section

Arrays are column-major. An element's tag says its type, and its slot holds it:

  tag  type                 slot                                             Julia value
  0    Empty                0                                                missing
  1    Double               bits                                             Float64
  2    String               offset into chars | length << 32 (code units)    String
  3    Boolean              0 or 1                                           Bool
  4    Error                Excel's code, e.g. 2042 for #N/A                 ExcelError
  5    LongLong             value                                            Int64
  6    Long                 value                                            Int32
  7    Integer              value                                            Int16
  8    Byte                 value                                            UInt8
  9    Single               Float32 bits                                     Float32
  10   Date                 days since 1899-12-30 (Excel's date serial)      Date
  11   DateTime             Excel's date serial, as a Double's bits          DateTime
  12   Null                 0                                                nothing
  13   Handle               as String: an object handle's "<id>@<session>"   the object (Excel -> Julia only)
  14   Nested               offset into blobs | length << 32 (bytes)         an array (or dictionary...) in an
                                                                             array or dictionary
  15   Dict                 as Nested: a rank-1 array of key1, value1, ...   Dict (rank 0 only)
  16   IntRange             as Nested: Int64 length, first, step             a range (rank 0 only)
  17   Failure              as String: the message                           (rank 0, a whole reply only)

The Excel types (Long, Integer, Byte, Single, Null) are VBA's, which the add-in keeps apart for a
Variant; on a worksheet every number is a Double. Offsets as well as lengths let a decoder start
anywhere, so big arrays are encoded and decoded in parallel; the slots of an all-Double array are
exactly that array's memory; and UTF-16, .NET's and Excel's own encoding, lets the add-in take its
strings straight from the chars section. A call is a rank-1 array: the function's name, then its
arguments, each an element (an array argument is Nested).
=#

const TAG_EMPTY = 0x00
const TAG_DOUBLE = 0x01
const TAG_STRING = 0x02
const TAG_BOOL = 0x03
const TAG_ERROR = 0x04
const TAG_INT64 = 0x05
const TAG_INT32 = 0x06
const TAG_INT16 = 0x07
const TAG_UINT8 = 0x08
const TAG_FLOAT32 = 0x09
const TAG_DATE = 0x0a
const TAG_DATETIME = 0x0b
const TAG_NULL = 0x0c
const TAG_HANDLE = 0x0d
const TAG_NESTED = 0x0e
const TAG_DICT = 0x0f
const TAG_INTRANGE = 0x10
const TAG_FAILURE = 0x11
const TAG_LAST = TAG_FAILURE

const WIRE_MAGIC = (UInt8('X'), UInt8('L'), UInt8('B'), UInt8('2'))
const MAX_DEPTH = 64           # of nesting, so that a malicious message can't exhaust the stack
const MAX_RANK = 32            # the most dimensions a .NET array can have, so the add-in can decode
const EXCEL_EPOCH_DAYS = 693594   # Dates.value(Date(1899, 12, 30)), day 0 of Excel's serial dates

_pad8(n::Integer) = (n + 7) & ~7

# Byte offsets (0-based) of the tags, slots, chars and blobs of a message of rank N with n elements
# and nchars code units of strings.
function _offsets(N::Int, n::Int, nchars::Int)
    t = 24 + 8N
    s = t + _pad8(n)
    c = s + 8n
    (t, s, c, c + _pad8(2nchars))
end

######################################################################################################
# Threading: an array of n elements is split into _nchunks(n) contiguous ranges of linear indices, one
# task each (_tforeach). One range, so no task, below PAR_MIN elements or with one thread. Chunks hold
# ~CHUNK elements rather than one per thread, so that threads left free when other programs hold some
# cores take on the remaining chunks.
const PAR_MIN = 100_000
const CHUNK = 100_000
_nchunks(n::Int) = Threads.nthreads() == 1 || n < PAR_MIN ? 1 : cld(n, CHUNK)
_chunk(n::Int, nc::Int, c::Int) = (div((c - 1) * n, nc) + 1):div(c * n, nc)

# f(c, range) for each chunk c of the nc chunks of 1:n, in parallel when nc > 1. A failure in a chunk
# is rethrown as itself, as it would be with one chunk, not wrapped in the tasks' exceptions.
function _tforeach(f, nc::Int, n::Int)
    nc == 1 && return (f(1, 1:n); nothing)
    try
        @sync for c in 1:nc
            Threads.@spawn f(c, _chunk(n, nc, c))
        end
    catch e
        if e isa CompositeException && !isempty(e.exceptions) && first(e.exceptions) isa TaskFailedException
            throw(first(e.exceptions).task.exception)
        end
        rethrow()
    end
    nothing
end

######################################################################################################
# Encoding

"""
    encode_for_xl(x) -> Vector{UInt8}

Encode `x` in the wire format (see the top of wireformat.jl), converting it to the values Excel and
VBA have: an array of rank 1 to 32, a dictionary, or a single value. Numbers keep the nearest VBA type
(Int32 is a Long, Int64 a LongLong...), types Excel has no equivalent for are sent as the text that
`show` gives (Symbols, Complex numbers in the form of Excel's COMPLEX function...), and NaN and Inf as
#N/A and #NUM!. Inverted by `decode_from_xl` and by the add-in's WireFormat.Decode.
"""
encode_for_xl(x) = _encode_elements(fill(x), ())          # a single value: rank 0
encode_for_xl(x::Tuple) = encode_for_xl([x[i] for i in eachindex(x)])
encode_for_xl(x::DataFrame) = encode_for_xl(_DataFrameMatrix(x))

function encode_for_xl(x::AbstractArray)
    N = ndims(x)
    N == 0 && return encode_for_xl(x[])
    N > MAX_RANK && throw(ArgumentError("Cannot send an array with more than $MAX_RANK dimensions to Excel"))
    if x isa Array{Float64} && all(isfinite, x)
        n = length(x)
        b = _alloc(size(x), 0, 0)
        t, s, _, _ = _offsets(N, n, 0)
        GC.@preserve b x begin
            fill!(view(b, t+1:t+n), TAG_DOUBLE)
            unsafe_copyto!(Ptr{Float64}(pointer(b, s + 1)), pointer(x), n)
        end
        return b
    end
    # Read by linear index 1:n - so copied first unless it is indexed that way already (not, e.g., an
    # OffsetArray, whose indices start elsewhere).
    linear = IndexStyle(x) isa IndexLinear && !Base.has_offset_axes(x)
    _encode_elements(linear ? x : _column_major(x), size(x))
end

# x's elements in a Vector, in column-major order, whatever x's indices.
function _column_major(x::AbstractArray)
    v = Vector{eltype(x)}(undef, length(x))
    for (i, e) in enumerate(x)
        v[i] = e
    end
    v
end

# A range of integers is sent as just its length, first value and step, so that 1:1000000 takes a few
# dozen bytes; the add-in computes each element in Int64, which is exact. Not when last(x) isn't
# first(x) + (length(x) - 1) * step(x): nothing stops a third-party AbstractRange from implementing
# step to mean something else. A Float64 range goes element by element: Julia computes its elements
# more precisely than first + i * step.
function encode_for_xl(x::AbstractRange{<:Union{Int8,Int16,Int32,Int64,UInt8,UInt16,UInt32}})
    n = length(x)
    f, s = Int64(first(x)), Int64(step(x))
    (n == 0 || Int64(last(x)) != f + (n - 1) * s) && return _encode_elements(x, size(x))
    b = _alloc((), 0, 24)
    _, sl, _, bl = _offsets(0, 1, 0)
    GC.@preserve b begin
        p = pointer(b)
        unsafe_store!(p + 24, TAG_INTRANGE)
        unsafe_store!(Ptr{UInt64}(p + sl), UInt64(24) << 32)
        unsafe_store!(Ptr{Int64}(p + bl), Int64(n))
        unsafe_store!(Ptr{Int64}(p + bl + 8), f)
        unsafe_store!(Ptr{Int64}(p + bl + 16), s)
    end
    b
end

# A dictionary: rank 0, its keys and values alternating in a nested rank-1 array.
function encode_for_xl(x::AbstractDict)
    kv = Vector{Any}(undef, 2length(x))
    for (i, (k, v)) in enumerate(x)
        kv[2i-1] = k
        kv[2i] = v
    end
    inner = encode_for_xl(kv)
    b = _alloc((), 0, length(inner))
    _, sl, _, bl = _offsets(0, 1, 0)
    GC.@preserve b inner begin
        p = pointer(b)
        unsafe_store!(p + 24, TAG_DICT)
        unsafe_store!(Ptr{UInt64}(p + sl), UInt64(length(inner)) << 32)
        unsafe_copyto!(p + bl, pointer(inner), length(inner))
    end
    b
end

"""
    encode_failure(message) -> Vector{UInt8}

The reply to a call or evaluation that failed: rank 0, a Failure holding the message. The add-in
shows it on a worksheet as "#<message>!" and raises it as an error in VBA, so a failure is never
mistaken for a result, whatever that result looks like.
"""
function encode_failure(message::AbstractString)
    b = encode_for_xl(String(message))
    b[25] = TAG_FAILURE    # the one tag of a rank-0 message
    b
end

# The elements of xs (indexable by linear index, column-major), as a message with dimensions dims.
# Two passes over the elements, per chunk, writing straight into the one output buffer. Pass 1
# converts each element to the value Excel gets (_lower), counts its chars and nested bytes, and
# keeps any element it converted, so that pass 2 needn't convert it again; an element that can't be
# sent stops its chunk, and is reported after the tasks.
function _encode_elements(xs, dims::Tuple)
    dims = map(Int, dims)     # size() of a range of UInt64 is UInt64s
    n = prod(dims; init=1)
    nc = _nchunks(n)
    chunk_nchars = zeros(Int, nc)
    chunk_nblob = zeros(Int, nc)
    converted = Vector{Any}(nothing, nc)   # per chunk: nothing, or each element's conversion (or nothing)
    bad = Vector{Any}(nothing, nc)
    _tforeach(nc, n) do c, r
        m = 0
        k = 0
        conv = nothing
        @inbounds for i in r
            v = xs[i]
            w = _lower(v)
            if w !== v
                conv === nothing && (conv = converted[c] = Vector{Any}(nothing, length(r)))
                conv[i-first(r)+1] = w
            end
            if w isa _Unsendable
                bad[c] = w.T
                return
            end
            m += _nchars(w)
            k += _nblob(w)
        end
        chunk_nchars[c] = m
        chunk_nblob[c] = k
    end
    for T in bad
        T === nothing || throw(ArgumentError("Cannot send a value of type $T to Excel"))
    end
    char_bases = cumsum([0; chunk_nchars])
    blob_bases = cumsum([0; chunk_nblob])
    nchars, nblob = char_bases[end], blob_bases[end]
    (nchars <= typemax(UInt32) && nblob <= typemax(UInt32)) ||
        throw(ArgumentError("Too much data to send to Excel in one value"))
    b = _alloc(dims, nchars, nblob)
    t, s, cpos, bpos = _offsets(length(dims), n, nchars)
    GC.@preserve b begin
        ptags = pointer(b, t + 1) - 1                 # ptags + i is element i's tag
        pslots = Ptr{UInt64}(pointer(b, s + 1)) - 8   # pslots + 8i its slot
        pchars = Ptr{UInt16}(pointer(b, cpos + 1))
        pblobs = pointer(b, bpos + 1)
        _tforeach(nc, n) do c, r
            ci = char_bases[c]
            cend = char_bases[c+1]
            bi = blob_bases[c]
            conv = converted[c]
            @inbounds for i in r
                u = conv === nothing ? nothing : conv[i-first(r)+1]
                w = u === nothing ? xs[i] : u
                tg, sl, ci, bi = _write!(pchars, ci, cend, pblobs, bi, w)
                unsafe_store!(ptags + i, tg)
                unsafe_store!(pslots + 8i, sl)
            end
        end
    end
    b
end

# A message's buffer for dimensions dims, with nchars code units of strings and nblob bytes of
# nested values: header written, padding zeroed.
function _alloc(dims::Tuple, nchars::Integer, nblob::Integer)
    N = length(dims)
    n = prod(dims; init=1)
    t, s, c, bl = _offsets(N, n, nchars)
    b = Vector{UInt8}(undef, bl + nblob)
    GC.@preserve b begin
        p = pointer(b)
        for (k, m) in enumerate(WIRE_MAGIC)
            unsafe_store!(p, m, k)
        end
        unsafe_store!(Ptr{UInt32}(p + 4), UInt32(N))
        unsafe_store!(Ptr{Int64}(p + 8), Int64(nchars))
        unsafe_store!(Ptr{Int64}(p + 16), Int64(nblob))
        for d in 1:N
            unsafe_store!(Ptr{Int64}(p + 16 + 8d), Int64(dims[d]))
        end
    end
    fill!(view(b, t+n+1:s), 0x00)
    fill!(view(b, c+2nchars+1:bl), 0x00)
    b
end

# The values _lower converts to, besides the ones it leaves as they are.
struct _XLDate
    serial::Int64
end
struct _XLDateTime
    serial::Float64
end
struct _Nested
    bytes::Vector{UInt8}
end
struct _Unsendable
    T::Type
end

"""
    _lower(v)

The value element `v` is sent as: a Float64, Float32, Int64, Int32, Int16, UInt8, Bool, String,
missing, nothing, ExcelError, _XLDate or _XLDateTime - or a _Nested message for an array, tuple or
dictionary, and _Unsendable for something that can't be sent. Returns `v` itself when it is already
one of those.
"""
_lower(v::Union{Float64,Float32,Int64,Int32,Int16,UInt8,Bool,Missing,ExcelError}) = v
_lower(v::AbstractString) = String(v)            # v itself for a String
_lower(::Nothing) = missing                      # Empty, as for missing
_lower(v::Int8) = Int16(v)                       # Integer in VBA
_lower(v::UInt16) = Int32(v)                     # Long
_lower(v::UInt32) = Int64(v)                     # LongLong
_lower(v::Float16) = Float32(v)                  # Single
_lower(v::Union{Int128,UInt64,UInt128,BigInt,Rational,BigFloat,Irrational}) = Float64(v)   # exact up to 2^53
_lower(v::Date) = _XLDate(Dates.value(v) - EXCEL_EPOCH_DAYS)
_lower(v::DateTime) = _XLDateTime(Dates.value(v) / 86_400_000 - EXCEL_EPOCH_DAYS)
_lower(v::AbstractChar) = string(isvalid(v) ? v : '�')
_lower(v::VersionNumber) = string(v)
_lower(v::Union{AbstractArray,Tuple,AbstractDict,DataFrame}) =
    try
        _Nested(encode_for_xl(v))
    catch e
        e isa ArgumentError ? _Unsendable(typeof(v)) : rethrow()
    end
_lower(v) = _show(v)                             # DataType, Symbol and anything else

_show(v) = sprint(show, "text/plain", v)

# Excel has no complex number type: its IMREAL, IMSUM etc. work on text such as "3+4i". So a complex
# number is sent as text in exactly the format of Excel's own COMPLEX function, with 15 significant
# digits (what Excel itself shows), "i" rather than "1i" for a unit imaginary part, and no imaginary
# part at all when it's zero - e.g. "3+4i", "-i", "1.5+i", "3". An infinite or NaN part gives #NUM!,
# as for a real Inf.
function _lower(z::Complex)
    re, im_ = Float64(real(z)) + 0.0, Float64(imag(z)) + 0.0   # + 0.0 turns -0.0 into 0.0
    (isfinite(re) && isfinite(im_)) || return ExcelError(2036)
    fmt(x) = @sprintf("%.15g", x)
    im_ == 0 && return fmt(re)
    imstr = (im_ == 1 ? "" : im_ == -1 ? "-" : fmt(im_)) * "i"
    re == 0 ? imstr : fmt(re) * (im_ > 0 ? "+" : "") * imstr
end

_nchars(w::String) = _utf16_length(w)
_nchars(w) = 0
_nblob(w::_Nested) = _pad8(length(w.bytes))
_nblob(w) = 0

# As VBA has no NaN or Inf: Inf is #NUM!, NaN #N/A.
_nonfinite_error(f::AbstractFloat) = UInt64(isnan(f) ? 2042 : 2036)

# (tag, slot, new chars position, new blobs position) for lowered element w. A string's code units
# are written at pchars + 2ci, a nested message at pblobs + bi.
@inline function _write!(pchars::Ptr{UInt16}, ci::Int, cend::Int, pblobs::Ptr{UInt8}, bi::Int, w)
    if w isa Float64
        isfinite(w) ? (TAG_DOUBLE, reinterpret(UInt64, w), ci, bi) : (TAG_ERROR, _nonfinite_error(w), ci, bi)
    elseif w isa String
        # The space was counted in pass 1: an array whose elements changed since mustn't overrun it.
        ci + _utf16_length(w) <= cend || throw(ArgumentError("An array's elements changed while it was being sent"))
        len = _write_utf16!(pchars + 2ci, w)
        (TAG_STRING, UInt64(ci) | (UInt64(len) << 32), ci + len, bi)
    elseif w isa Bool
        (TAG_BOOL, UInt64(w), ci, bi)
    elseif w isa Int64
        (TAG_INT64, reinterpret(UInt64, w), ci, bi)
    elseif w === missing
        (TAG_EMPTY, UInt64(0), ci, bi)
    elseif w isa ExcelError
        (TAG_ERROR, reinterpret(UInt64, Int64(w.code)), ci, bi)
    elseif w isa Float32
        isfinite(w) ? (TAG_FLOAT32, UInt64(reinterpret(UInt32, w)), ci, bi) : (TAG_ERROR, _nonfinite_error(w), ci, bi)
    elseif w isa Int32
        (TAG_INT32, reinterpret(UInt64, Int64(w)), ci, bi)
    elseif w isa Int16
        (TAG_INT16, reinterpret(UInt64, Int64(w)), ci, bi)
    elseif w isa UInt8
        (TAG_UINT8, UInt64(w), ci, bi)
    elseif w isa _XLDate
        (TAG_DATE, reinterpret(UInt64, w.serial), ci, bi)
    elseif w isa _XLDateTime
        (TAG_DATETIME, reinterpret(UInt64, w.serial), ci, bi)
    else
        bytes = (w::_Nested).bytes
        len = length(bytes)
        GC.@preserve bytes unsafe_copyto!(pblobs + bi, pointer(bytes), len)
        for k in len+1:_pad8(len)
            unsafe_store!(pblobs + bi, 0x00, k)
        end
        (TAG_NESTED, UInt64(bi) | (UInt64(len) << 32), ci, bi + _pad8(len))
    end
end

function _utf16_length(s::String)
    isascii(s) && return ncodeunits(s)
    k = 0
    for ch in s
        k += isvalid(ch) && UInt32(ch) >= 0x10000 ? 2 : 1   # an invalid character becomes U+FFFD
    end
    k
end

# Writes s as UTF-16 at p, returning the number of code units; an invalid character becomes U+FFFD.
function _write_utf16!(p::Ptr{UInt16}, s::String)
    if isascii(s)
        n = ncodeunits(s)
        GC.@preserve s begin
            q = pointer(s)
            for k in 1:n
                unsafe_store!(p, UInt16(unsafe_load(q, k)), k)
            end
        end
        return n
    end
    k = 0
    for ch in s
        u = isvalid(ch) ? UInt32(ch) : UInt32(0xFFFD)
        if u < 0x10000
            unsafe_store!(p, u % UInt16, k += 1)
        else
            u -= 0x10000
            unsafe_store!(p, (0xD800 + (u >> 10)) % UInt16, k += 1)
            unsafe_store!(p, (0xDC00 + (u & 0x3FF)) % UInt16, k += 1)
        end
    end
    k
end

# A DataFrame as Excel gets it: a header row of column names above the data, read straight from the
# columns rather than copied into a Matrix{Any}.
struct _DataFrameMatrix <: AbstractMatrix{Any}
    names::Vector{String}
    cols::Vector{AbstractVector}
    nrow::Int
end
_DataFrameMatrix(df::DataFrame) = _DataFrameMatrix(names(df), collect(AbstractVector, eachcol(df)), DataFrames.nrow(df))
Base.size(m::_DataFrameMatrix) = (m.nrow + 1, length(m.names))
Base.IndexStyle(::Type{_DataFrameMatrix}) = IndexLinear()
function Base.getindex(m::_DataFrameMatrix, i::Int)
    col, row = divrem(i - 1, m.nrow + 1)
    row == 0 ? m.names[col+1] : m.cols[col+1][row]
end

######################################################################################################
# Decoding

"""
    decode_from_xl(b::Vector{UInt8})

Decode a message in the wire format (see the top of wireformat.jl): an array (typed when every
element has the same type, e.g. `Matrix{Float64}`, otherwise `Array{Any}`), a dictionary, or a single
value. An object handle decodes to the object it refers to. Throws an `ArgumentError` for a malformed
message. Inverse of `encode_for_xl`.
"""
decode_from_xl(b::Vector{UInt8}) =
    # The slots are read as UInt64s in place, which needs b's memory 8-byte aligned (a new Vector's is).
    _decode(UInt(pointer(b)) % 8 == 0 ? b : copy(b), 0, length(b), 1)

is_wire_message(b::AbstractVector{UInt8}) = length(b) >= 24 && all(b[k] == WIRE_MAGIC[k] for k in 1:4)

"""
    failure_message(b::Vector{UInt8})

The message of a reply that is a Failure (see `encode_failure`), else `nothing`.
"""
function failure_message(b::Vector{UInt8})
    (is_wire_message(b) && length(b) >= 40 && all(iszero, view(b, 5:8)) && b[25] == TAG_FAILURE) || return nothing
    s = copy(b)
    s[25] = TAG_STRING
    decode_from_xl(s)
end

_malformed(what) = throw(ArgumentError("Malformed wire-format message: $what"))

# The message in b[start+1:start+len]; start is a multiple of 8, so the slots are aligned.
function _decode(b::Vector{UInt8}, start::Int, len::Int, depth::Int)
    depth <= MAX_DEPTH || _malformed("nested more than $MAX_DEPTH deep")
    (0 <= start && len >= 24 && start + len <= length(b) && start % 8 == 0) || _malformed("bad bounds")
    GC.@preserve b begin
        p = pointer(b, start + 1)
        all(unsafe_load(p, k) == WIRE_MAGIC[k] for k in 1:4) || _malformed("no \"XLB2\" at the start")
        rank = Int(unsafe_load(Ptr{UInt32}(p + 4)))
        nchars = unsafe_load(Ptr{Int64}(p + 8))
        nblob = unsafe_load(Ptr{Int64}(p + 16))
        rank <= MAX_RANK || _malformed("rank $rank")
        len >= 24 + 8rank || _malformed("truncated header")
        dims = ntuple(d -> Int(unsafe_load(Ptr{Int64}(p + 16 + 8d))), rank)
        n = 1
        for d in dims
            0 <= d <= typemax(Int32) || _malformed("dimension $d")
            n = Base.checked_mul(n, d)
        end
        (0 <= nchars <= typemax(UInt32) && 0 <= nblob <= typemax(UInt32) && n <= len) ||
            _malformed("section sizes")
        t, s, c, bl = _offsets(rank, n, Int(nchars))
        bl + nblob == len || _malformed("length $len does not match its sections")
        # Views of b's memory, no copies; everything built from them is copied out before returning.
        tags = unsafe_wrap(Array, p + t, n)
        slots = unsafe_wrap(Array, Ptr{UInt64}(p + s), n)
        chars = unsafe_wrap(Array, Ptr{UInt16}(p + c), Int(nchars))
        # The nested values (and an integer range's three Int64s) must fill the blobs one after
        # another, in element order, as encode_for_xl and the add-in write them - so that no two
        # share bytes, which would let a small message decode to an enormous value.
        pos = 0
        @inbounds for i in 1:n
            if tags[i] in (TAG_NESTED, TAG_DICT, TAG_INTRANGE)
                Int(slots[i] % UInt32) == pos || _malformed("nested values out of order")
                pos += _pad8(Int(slots[i] >> 32))
            end
        end
        pos == nblob || _malformed("nested values that don't fill their section")
        m = _Message(b, tags, slots, chars, start + bl, Int(nblob), depth)
        rank == 0 ? _decode_single(m) : _decode_array(m, dims)
    end
end

struct _Message
    b::Vector{UInt8}           # the whole buffer
    tags::Vector{UInt8}
    slots::Vector{UInt64}
    chars::Vector{UInt16}
    blobs::Int                 # 0-based offset of the blobs section in b
    nblob::Int
    depth::Int
end

# A rank-0 message: its one element, which can also be a dictionary or a range.
function _decode_single(m::_Message)
    tg, sl = m.tags[1], m.slots[1]
    if tg == TAG_DICT
        kv = _decode_nested(m, sl)
        (kv isa AbstractVector && iseven(length(kv))) || _malformed("a dictionary's keys and values")
        d = Dict{Any,Any}()
        for i in 1:2:length(kv)
            d[kv[i]] = kv[i+1]
        end
        return _maybe_typed(d)
    elseif tg == TAG_INTRANGE
        off, len = Int(sl % UInt32), Int(sl >> 32)
        (len == 24 && off % 8 == 0 && off + 24 <= m.nblob) || _malformed("an integer range")
        b = m.b
        n, f, s = GC.@preserve b begin
            q = Ptr{Int64}(pointer(b, m.blobs + off + 1))
            (unsafe_load(q, 1), unsafe_load(q, 2), unsafe_load(q, 3))
        end
        n >= 1 || _malformed("an integer range of length $n")
        return s == 1 ? (f:f+n-1) : (f:s:f+(n-1)*s)
    elseif tg == TAG_FAILURE
        error("Failure sent to Julia: ", _string(m, sl))
    end
    _element(m, tg, sl)
end

function _decode_array(m::_Message, dims::NTuple{N,Int}) where {N}
    n = length(m.tags)
    counts = zeros(Int, Int(TAG_LAST) + 1)
    @inbounds for tg in m.tags
        tg <= TAG_LAST || _malformed("tag $tg")
        counts[tg+1] += 1
    end
    for tg in (TAG_DICT, TAG_INTRANGE, TAG_FAILURE)
        counts[tg+1] == 0 || _malformed("tag $tg in an array")
    end
    if n > 0 && counts[TAG_DOUBLE+1] == n
        out = Array{Float64,N}(undef, dims)
        GC.@preserve out m unsafe_copyto!(pointer(out), Ptr{Float64}(pointer(m.slots)), n)
        return out
    elseif n > 0 && counts[TAG_INT64+1] == n
        out = Array{Int64,N}(undef, dims)
        GC.@preserve out m unsafe_copyto!(pointer(out), Ptr{Int64}(pointer(m.slots)), n)
        return out
    elseif n > 0 && counts[TAG_STRING+1] == n
        out = Array{String,N}(undef, dims)
        _tforeach(_nchunks(n), n) do _, r
            @inbounds for i in r
                out[i] = _string(m, m.slots[i])
            end
        end
        return out
    end
    out = Array{Any,N}(undef, dims)
    _tforeach(_nchunks(n), n) do _, r
        @inbounds for i in r
            out[i] = _element(m, m.tags[i], m.slots[i])
        end
    end
    # Every element the same type (all Bool, or handles to Float64s mixed with Doubles): typed.
    _maybe_typed(out)
end

@inline function _element(m::_Message, tg::UInt8, sl::UInt64)
    tg == TAG_DOUBLE && return reinterpret(Float64, sl)
    tg == TAG_STRING && return _string(m, sl)
    tg == TAG_EMPTY && return missing
    tg == TAG_BOOL && return sl != 0
    tg == TAG_INT64 && return reinterpret(Int64, sl)
    tg == TAG_ERROR && return ExcelError(Int(reinterpret(Int64, sl)))
    tg == TAG_INT32 && return Int32(reinterpret(Int64, sl))
    tg == TAG_INT16 && return Int16(reinterpret(Int64, sl))
    tg == TAG_UINT8 && return UInt8(sl)
    tg == TAG_FLOAT32 && return reinterpret(Float32, UInt32(sl))
    tg == TAG_DATE && return Date(1899, 12, 30) + Dates.Day(reinterpret(Int64, sl))
    tg == TAG_DATETIME && return DateTime(1899, 12, 30) + Dates.Millisecond(round(Int64, reinterpret(Float64, sl) * 86_400_000))
    tg == TAG_NULL && return nothing
    tg == TAG_HANDLE && return _lookup_handle(_string(m, sl))
    tg == TAG_NESTED && return _decode_nested(m, sl)
    _malformed("tag $tg")
end

function _decode_nested(m::_Message, sl::UInt64)
    off, len = Int(sl % UInt32), Int(sl >> 32)
    off + len <= m.nblob || _malformed("a nested value out of range")
    _decode(m.b, m.blobs + off, len, m.depth + 1)
end

# The string at the offset and length packed in slot sl.
@inline function _string(m::_Message, sl::UInt64)
    chars = m.chars
    off = Int(sl % UInt32)
    len = Int(sl >> 32)
    off + len <= length(chars) || _malformed("a string out of range")
    ascii = true
    @inbounds for k in off+1:off+len
        ascii &= chars[k] < 0x80
    end
    if ascii
        v = Base.StringVector(len)
        @inbounds for k in 1:len
            v[k] = chars[off+k] % UInt8
        end
        return String(v)
    end
    transcode(String, view(chars, off+1:off+len))
end

# Convert Array{Any} to a typed array when all elements share the same concrete type.
function _maybe_typed(a::Array{Any})
    isempty(a) && return a
    T = typeof(a[1])
    all(x -> typeof(x) === T, a) || return a
    try
        convert(Array{T}, a)
    catch
        a
    end
end

# Convert Dict{Any,Any} to a typed Dict{K,V} when every key shares a concrete type K and every value
# shares a concrete type V - as _maybe_typed does for arrays.
function _maybe_typed(d::Dict{Any,Any})
    isempty(d) && return d
    ks = collect(keys(d))
    vs = collect(values(d))
    K = typeof(ks[1])
    V = typeof(vs[1])
    (all(x -> typeof(x) === K, ks) && all(x -> typeof(x) === V, vs)) || return d
    try
        Dict{K,V}(d)
    catch
        d
    end
end
