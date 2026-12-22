#=
Binary wire format - PROTOTYPE (experimental branch). Used by JuliaCall when the add-in is switched to it
(JuliaDiagSetWireFormat), and benchmarked against the text format by bench/codec_bench.jl and
bench/Run-ExcelBench.ps1. Mirrored by the add-in's WireFormatBinary.cs.

An array of rank 1 to 9, column-major, all integers little-endian:

  offset 0   4 bytes   magic "XLB1"
         4   UInt32    rank
         8   Int64     dims[1..rank]
         T   UInt8     tags[1..n]            (T = 8 + 8 * rank, n = prod(dims)),
                                             then zero bytes up to a multiple of 8
         S   UInt64    slots[1..n]           (S = T + n rounded up to a multiple of 8)
         C   UInt16    chars[...]            (C = S + 8n): every string's UTF-16 code units,
                                             end to end, to the end of the buffer

Each element is a one-byte tag and an 8-byte slot:

  tag  type                slot
  0    empty (missing)     0
  1    Float64             its bits (encode_binary sends NaN as #N/A and Inf as #NUM!, as
                           encode_for_xl does; a decoder accepts any bits)
  2    String              low 32 bits: offset into chars (in code units, 0-based); high 32: length
  3    Bool                0 or 1
  4    ExcelError          the error code, e.g. 2042 for #N/A
  5    Int64               the value (Julia -> Excel only; a worksheet gets a Double)

Offsets as well as lengths, so that a decoder can start anywhere (threads), and the slots of an
all-Float64 array are exactly that array's memory.

A JuliaCall in this format (the add-in's JuliaDiagSetWireFormat("binary")) POSTs a call container
to /call or /callkw: its parts are the function name and each argument, a range as a binary array
and anything else in the text format:

  "XLC1", UInt32 count, then per part: UInt32 kind (0 text, UTF-8; 1 binary array), UInt32 0,
  Int64 length, the bytes, zero bytes up to a multiple of 8.

The reply is a binary array (Content-Type application/octet-stream) when the result is a non-empty
array of rank 1 or 2 that encode_binary can encode, and in the text format otherwise.
=#

const BIN_TAG_EMPTY = 0x00
const BIN_TAG_DOUBLE = 0x01
const BIN_TAG_STRING = 0x02
const BIN_TAG_BOOL = 0x03
const BIN_TAG_ERROR = 0x04
const BIN_TAG_INT = 0x05

is_binary_wire(b::AbstractVector{UInt8}) =
    length(b) >= 8 && b[1] == UInt8('X') && b[2] == UInt8('L') && b[3] == UInt8('B') && b[4] == UInt8('1')

_pad8(n::Int) = (n + 7) & ~7

"""
    decode_binary(b::Vector{UInt8})

Decode an array in the binary wire format (see the top of binary.jl). Returns `Array{Float64}`
when every element is a Float64, another typed array when every element has the same type,
otherwise `Array{Any}`; empty cells decode to `missing`, as with `decode_from_xl`.
"""
decode_binary(b::Vector{UInt8}) = decode_binary(b, 0, length(b))

# The array in b[start+1:start+len], with start a multiple of 8 (so the slots are aligned).
function decode_binary(b::Vector{UInt8}, start::Int, len::Int)
    (0 <= start && start + len <= length(b)) || throw(ArgumentError("binary wire format: part out of range"))
    is_binary_wire(view(b, start+1:start+len)) || throw(ArgumentError("not in the binary wire format"))
    GC.@preserve b begin
        p = pointer(b, start + 1)
        rank = Int(unsafe_load(Ptr{UInt32}(p + 4)))
        1 <= rank <= 9 || throw(ArgumentError("binary wire format: rank $rank"))
        len >= 8 + 8rank || throw(ArgumentError("binary wire format: truncated header"))
        dims = ntuple(d -> Int(unsafe_load(Ptr{Int64}(p + 8d))), rank)
        n = prod(dims)
        t = 8 + 8rank
        s = t + _pad8(n)
        c = s + 8n
        (len >= c && iseven(len - c)) ||
            throw(ArgumentError("binary wire format: length $len does not match dims $dims"))
        # Views of b's memory, no copies; everything built from them is copied out before returning.
        tags = unsafe_wrap(Array, p + t, n)
        slots = unsafe_wrap(Array, Ptr{UInt64}(p + s), n)
        chars = unsafe_wrap(Array, Ptr{UInt16}(p + c), (len - c) >> 1)
        _decode_binary(tags, slots, chars, dims)
    end
end

is_call_container(b::AbstractVector{UInt8}) =
    length(b) >= 8 && b[1] == UInt8('X') && b[2] == UInt8('L') && b[3] == UInt8('C') && b[4] == UInt8('1')

"""
    decode_call_container(b::Vector{UInt8}) -> Vector{Any}

The function name and arguments of a JuliaCall in the binary format (see the top of binary.jl):
the same vector `decode_from_xl` gives for a text-format call.
"""
function decode_call_container(b::Vector{UInt8})
    is_call_container(b) || throw(ArgumentError("not a binary call container"))
    count = Int(GC.@preserve b unsafe_load(Ptr{UInt32}(pointer(b, 5))))
    parts = Vector{Any}(undef, count)
    pos = 8
    for i in 1:count
        pos + 16 <= length(b) || throw(ArgumentError("binary call container: truncated"))
        kind, len = GC.@preserve b (unsafe_load(Ptr{UInt32}(pointer(b, pos + 1))), Int(unsafe_load(Ptr{Int64}(pointer(b, pos + 9)))))
        start = pos + 16
        (len >= 0 && start + len <= length(b)) || throw(ArgumentError("binary call container: part $i out of range"))
        parts[i] = kind == 1 ? decode_binary(b, start, len) :
                   kind == 0 ? decode_from_xl(String(b[start+1:start+len])) :
                   throw(ArgumentError("binary call container: part kind $kind"))
        pos = start + _pad8(len)
    end
    parts
end

"""
    encode_result_binary(x) -> Union{Vector{UInt8},String}

The reply to a binary-format JuliaCall: `encode_binary(x)` for a non-empty array of rank 1 or 2
whose elements it can encode, otherwise the text format (`_encode_result_for_xl`).
"""
function encode_result_binary(x)
    if x isa AbstractArray && ndims(x) in (1, 2) && !isempty(x)
        # No garbage collection during the encode, whose one allocation is the reply buffer:
        # allocating it just after a decode of millions of strings triggered a collection that
        # had to mark them all (~1 s for 10M). The server collects after replying instead
        # (_schedule_idle_gc). _encode_gc_off[] = false allows it, for comparison.
        was_enabled = _encode_gc_off[] ? GC.enable(false) : true
        try
            return encode_binary(x)
        catch e
            e isa ArgumentError || rethrow()
        finally
            was_enabled && GC.enable(true)
        end
    end
    _encode_result_for_xl(x)
end

const _encode_gc_off = Ref(true)

# Threading: an array of n elements is split into _bin_nchunks(n) contiguous ranges of linear
# indices, one task each (_bin_tforeach). One range, so no task, below _BIN_PAR_MIN elements or
# with one thread. The format makes this possible: every element's slot, including a string's
# offset into chars, can be read or written without looking at any other element.
# Chunks of ~100,000 elements, rather than one per thread, so that when other programs hold some
# cores the threads that are free take on the remaining chunks: with one chunk per thread, a call
# waited for the slowest thread (encodes measured at 40 ms in some runs and 800+ ms in others).
const _BIN_PAR_MIN = 100_000
const _BIN_CHUNK = 100_000
_bin_nchunks(n::Int) = Threads.nthreads() == 1 || n < _BIN_PAR_MIN ? 1 : cld(n, _BIN_CHUNK)
_bin_chunk(n::Int, nc::Int, c::Int) = (div((c - 1) * n, nc) + 1):div(c * n, nc)

# f(c, range) for each chunk c of the nc chunks of 1:n, in parallel when nc > 1. A failure in a chunk
# surfaces as a CompositeException; encode_binary avoids that for unencodable elements (see there).
function _bin_tforeach(f, nc::Int, n::Int)
    nc == 1 && return (f(1, 1:n); nothing)
    @sync for c in 1:nc
        Threads.@spawn f(c, _bin_chunk(n, nc, c))
    end
    nothing
end

function _decode_binary(tags::Vector{UInt8}, slots::Vector{UInt64}, chars::Vector{UInt16}, dims::NTuple{N,Int}) where {N}
    n = length(tags)
    counts = zeros(Int, 6)
    @inbounds for tg in tags
        tg <= BIN_TAG_INT || throw(ArgumentError("binary wire format: unknown tag $tg"))
        counts[tg+1] += 1
    end
    if counts[BIN_TAG_DOUBLE+1] == n
        out = Array{Float64,N}(undef, dims)
        GC.@preserve out slots unsafe_copyto!(pointer(out), Ptr{Float64}(pointer(slots)), n)
        return out
    elseif counts[BIN_TAG_STRING+1] == n
        out = Array{String,N}(undef, dims)
        _bin_tforeach(_bin_nchunks(n), n) do _, r
            @inbounds for i in r
                out[i] = _bin_string(chars, slots[i])
            end
        end
        return out
    end
    out = Array{Any,N}(undef, dims)
    _bin_tforeach(_bin_nchunks(n), n) do _, r
        @inbounds for i in r
            tg = tags[i]
            v = slots[i]
            out[i] = tg == BIN_TAG_DOUBLE ? reinterpret(Float64, v) :
                     tg == BIN_TAG_STRING ? _bin_string(chars, v) :
                     tg == BIN_TAG_EMPTY ? missing :
                     tg == BIN_TAG_BOOL ? (v != 0) :
                     tg == BIN_TAG_ERROR ? ExcelError(Int(v % Int64)) :
                     reinterpret(Int64, v)
        end
    end
    # All the same type, but not Float64 or String (e.g. all Bool): as _maybe_typed would.
    any(==(n), counts) ? _maybe_typed(out) : out
end

# The string in chars at the offset and length packed in slot.
@inline function _bin_string(chars::Vector{UInt16}, slot::UInt64)
    off = Int(slot % UInt32)
    len = Int(slot >> 32)
    off + len <= length(chars) || throw(ArgumentError("binary wire format: string out of range"))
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

"""
    encode_binary(x::AbstractArray) -> Vector{UInt8}

Encode an array (rank 1 to 9) in the binary wire format (see the top of binary.jl). Elements may
be Float64 (or another Real, sent as Float64), Integer (Int64), AbstractString, Bool, missing or
nothing (empty) and ExcelError; anything else is an error in this prototype.
"""
function encode_binary(x::AbstractArray)
    N = ndims(x)
    1 <= N <= 9 || throw(ArgumentError("binary wire format: rank $N"))
    n = length(x)
    if x isa Array{Float64} && all(isfinite, x)
        b = _bin_alloc(size(x), 0)
        t, s, _ = _bin_offsets(N, n)
        GC.@preserve b x begin
            fill!(view(b, t+1:t+n), BIN_TAG_DOUBLE)
            unsafe_copyto!(Ptr{Float64}(pointer(b, s + 1)), pointer(x), n)
        end
        return b
    end
    xs = IndexStyle(x) isa IndexLinear ? x : collect(x)   # x[i] by linear index, cheaply
    # Two passes over the elements, per chunk, writing straight into the one output buffer: no
    # temporary arrays, which would cost garbage collections (on 10M strings, measured up to 0.8 s
    # per encode in the server). Pass 1 counts each chunk's UTF-16 code units and checks every
    # element can be encoded; one that can't stops its chunk and is reported here, after the tasks,
    # as a plain ArgumentError (encode_result_binary falls back to text).
    t0 = time_ns()
    nc = _bin_nchunks(n)
    chunk_nchars = zeros(Int, nc)
    bad = Vector{Any}(nothing, nc)
    _bin_tforeach(nc, n) do c, r
        m = 0
        @inbounds for i in r
            v = xs[i]
            k = _bin_nchars(v)
            if k < 0
                bad[c] = typeof(v)
                return
            end
            m += k
        end
        chunk_nchars[c] = m
    end
    for T in bad
        T === nothing || throw(ArgumentError("binary wire format prototype: cannot encode a $T"))
    end
    # Pass 2: tags, slots and strings; each chunk's strings start where the previous chunks' end.
    bases = cumsum([0; chunk_nchars])
    nchars = bases[end]
    nchars <= typemax(UInt32) || throw(ArgumentError("binary wire format: strings too long"))
    t1 = time_ns()
    b = _bin_alloc(size(x), nchars)
    t2 = time_ns()
    t, s, cpos = _bin_offsets(N, n)
    GC.@preserve b begin
        ptags = pointer(b, t + 1) - 1                 # ptags + i is element i's tag
        pslots = Ptr{UInt64}(pointer(b, s + 1)) - 8   # pslots + 8i its slot
        pchars = Ptr{UInt16}(pointer(b, cpos + 1))
        _bin_tforeach(nc, n) do c, r
            pos = bases[c]
            @inbounds for i in r
                tg, sl, pos = _bin_write!(pchars, pos, xs[i])
                unsafe_store!(ptags + i, tg)
                unsafe_store!(pslots + 8i, sl)
            end
        end
    end
    _bin_encode_phases[] = string("count=", round((t1 - t0) / 1e6; digits=1), " alloc=", round((t2 - t1) / 1e6; digits=1),
        " write=", round((time_ns() - t2) / 1e6; digits=1))
    b
end

# encode_binary's last phase times (ms), added to the server's X-CallFromExcel-Timing.
const _bin_encode_phases = Ref("")

# The number of UTF-16 code units element v adds to the chars (0 for a non-string), or -1 if it
# can't be encoded. Must agree with _bin_write!.
@inline function _bin_nchars(v)
    v isa AbstractString && return _utf16_length(v)
    (v isa Real || v === missing || v === nothing || v isa ExcelError) ? 0 : -1
end

function _utf16_length(s::AbstractString)
    s isa String && isascii(s) && return ncodeunits(s)
    k = 0
    for ch in s
        k += isvalid(ch) && UInt32(ch) >= 0x10000 ? 2 : 1   # an invalid character becomes U+FFFD
    end
    k
end

# (tag, slot, new pos) for element v, which _bin_nchars said can be encoded; a string's UTF-16
# code units are written at pchars + 2pos, and its slot holds pos (its offset into the chars).
@inline function _bin_write!(pchars::Ptr{UInt16}, pos::Int, v)
    if v isa Float64
        tg, sl = isfinite(v) ? (BIN_TAG_DOUBLE, reinterpret(UInt64, v)) : _bin_nonfinite(v)
        (tg, sl, pos)
    elseif v isa AbstractString
        len = _write_utf16!(pchars + 2pos, v)
        (BIN_TAG_STRING, UInt64(pos) | (UInt64(len) << 32), pos + len)
    elseif v isa Bool
        (BIN_TAG_BOOL, UInt64(v), pos)
    elseif v === missing || v === nothing
        (BIN_TAG_EMPTY, UInt64(0), pos)
    elseif v isa ExcelError
        (BIN_TAG_ERROR, reinterpret(UInt64, Int64(v.code)), pos)
    elseif v isa Int64
        (BIN_TAG_INT, reinterpret(UInt64, v), pos)
    else
        f = Float64(v)::Float64
        tg, sl = isfinite(f) ? (BIN_TAG_DOUBLE, reinterpret(UInt64, f)) : _bin_nonfinite(f)
        (tg, sl, pos)
    end
end

# Writes s as UTF-16 at p, returning the number of code units; invalid characters become U+FFFD,
# as encode_for_xl's xl_valid does.
function _write_utf16!(p::Ptr{UInt16}, s::AbstractString)
    if s isa String && isascii(s)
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

# Byte offsets (0-based) of the tags, slots and chars of an array of rank N with n elements.
_bin_offsets(N, n) = (t = 8 + 8N; s = t + _pad8(n); (t, s, s + 8n))

# A buffer for an array of size dims with nchars UTF-16 code units of strings, header written
# and tag padding zeroed.
function _bin_alloc(dims, nchars)
    N = length(dims)
    n = prod(dims; init=1)
    t, s, c = _bin_offsets(N, n)
    b = Vector{UInt8}(undef, c + 2nchars)
    b[1:4] .= codeunits("XLB1")
    GC.@preserve b begin
        p = pointer(b)
        unsafe_store!(Ptr{UInt32}(p + 4), UInt32(N))
        for d in 1:N
            unsafe_store!(Ptr{Int64}(p + 8d), Int64(dims[d]))
        end
    end
    b[t+n+1:s] .= 0x00
    b
end

# As encode_for_xl(::Float64): Inf is #NUM!, NaN #N/A.
_bin_nonfinite(f::Float64) = (BIN_TAG_ERROR, UInt64(isnan(f) ? 2042 : 2036))
