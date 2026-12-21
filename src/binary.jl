#=
Binary wire format - PROTOTYPE (experimental branch). Not yet used by the HTTP server or the
add-in; benchmarked against the text format by bench/codec_bench.jl. Mirrored by the add-in's
WireFormatBinary.cs.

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
        try
            return encode_binary(x)
        catch e
            e isa ArgumentError || rethrow()
        end
    end
    _encode_result_for_xl(x)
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
        @inbounds for i in 1:n
            out[i] = _bin_string(chars, slots[i])
        end
        return out
    end
    out = Array{Any,N}(undef, dims)
    @inbounds for i in 1:n
        tg = tags[i]
        v = slots[i]
        out[i] = tg == BIN_TAG_DOUBLE ? reinterpret(Float64, v) :
                 tg == BIN_TAG_STRING ? _bin_string(chars, v) :
                 tg == BIN_TAG_EMPTY ? missing :
                 tg == BIN_TAG_BOOL ? (v != 0) :
                 tg == BIN_TAG_ERROR ? ExcelError(Int(v % Int64)) :
                 reinterpret(Int64, v)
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
    tags = Vector{UInt8}(undef, n)
    slots = Vector{UInt64}(undef, n)
    chars = UInt16[]
    for (i, v) in enumerate(x)
        tags[i], slots[i] = _bin_element!(chars, v)
    end
    b = _bin_alloc(size(x), length(chars))
    t, s, c = _bin_offsets(N, n)
    GC.@preserve b tags slots chars begin
        unsafe_copyto!(pointer(b, t + 1), pointer(tags), n)
        unsafe_copyto!(Ptr{UInt64}(pointer(b, s + 1)), pointer(slots), n)
        unsafe_copyto!(Ptr{UInt16}(pointer(b, c + 1)), pointer(chars), length(chars))
    end
    b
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

# (tag, slot) of one element; a string's code units are appended to chars.
@inline function _bin_element!(chars::Vector{UInt16}, v)
    if v isa Float64
        isfinite(v) ? (BIN_TAG_DOUBLE, reinterpret(UInt64, v)) : _bin_nonfinite(v)
    elseif v isa AbstractString
        off = length(chars)
        _append_utf16!(chars, v)
        len = length(chars) - off
        (off + len <= typemax(UInt32)) || throw(ArgumentError("binary wire format: strings too long"))
        (BIN_TAG_STRING, UInt64(off) | (UInt64(len) << 32))
    elseif v isa Bool
        (BIN_TAG_BOOL, UInt64(v))
    elseif v === missing || v === nothing
        (BIN_TAG_EMPTY, UInt64(0))
    elseif v isa ExcelError
        (BIN_TAG_ERROR, reinterpret(UInt64, Int64(v.code)))
    elseif v isa Int64
        (BIN_TAG_INT, reinterpret(UInt64, v))
    elseif v isa Real
        f = Float64(v)
        isfinite(f) ? (BIN_TAG_DOUBLE, reinterpret(UInt64, f)) : _bin_nonfinite(f)
    else
        throw(ArgumentError("binary wire format prototype: cannot encode a $(typeof(v))"))
    end
end

# As encode_for_xl(::Float64): Inf is #NUM!, NaN #N/A.
_bin_nonfinite(f::Float64) = (BIN_TAG_ERROR, UInt64(isnan(f) ? 2042 : 2036))

# Appends s as UTF-16; invalid characters become U+FFFD, as encode_for_xl's xl_valid does.
function _append_utf16!(chars::Vector{UInt16}, s::AbstractString)
    if s isa String && isascii(s)
        off = length(chars)
        cu = codeunits(s)
        resize!(chars, off + length(cu))
        @inbounds for k in eachindex(cu)
            chars[off+k] = cu[k]
        end
        return chars
    end
    for ch in s
        u = isvalid(ch) ? UInt32(ch) : UInt32(0xFFFD)
        if u < 0x10000
            push!(chars, u % UInt16)
        else
            u -= 0x10000
            push!(chars, (0xD800 + (u >> 10)) % UInt16, (0xDC00 + (u & 0x3FF)) % UInt16)
        end
    end
    chars
end
