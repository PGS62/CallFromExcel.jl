#=
Julia half of the codec benchmark; normally run by Run-CodecBench.ps1 (same folder).

    julia --startup-file=no --project=<repo> bench/codec_bench.jl <dir> [runs]

For each <dir>/<payload>.<format>.cs.wire written by the C# bench (the bytes the add-in would
POST for that payload), times what the /call handler does with them - bytes to String, decode -
and then encoding the decoded value back (the reply of an identity call), which it writes to
<dir>/<payload>.<format>.jl.wire for the C# bench to decode. Appends to <dir>/results.csv.
=#

using CallFromExcel
using Printf
const decode_from_xl = CallFromExcel.decode_from_xl
const encode_for_xl = CallFromExcel.encode_for_xl
const decode_binary = CallFromExcel.decode_binary
const encode_binary = CallFromExcel.encode_binary

median(v) = sort(v)[length(v) ÷ 2 + 1]    # as the C# bench reports it

# Times f(setup()) over `runs` runs after one warm-up, with a full GC before each (setup not
# timed); returns (times_ms, last result).
function timeit(f, runs; setup=() -> nothing)
    times = Float64[]
    local result
    for r in 0:runs
        result = nothing
        arg = setup()
        GC.gc()
        t = time_ns()
        result = f(arg)
        r > 0 && push!(times, (time_ns() - t) / 1e6)
    end
    times, result
end

function report(csv, payload, format, stage, times, nbytes)
    mn, md = minimum(times), median(times)
    @printf("%-14s %-7s %-14s min %8.1f ms  median %8.1f ms\n", payload, format, stage, mn, md)
    header = !isfile(csv)
    open(csv, "a") do io
        header && println(io, "payload,format,stage,min_ms,median_ms,wire_bytes")
        @printf(io, "%s,%s,%s,%.1f,%.1f,%d\n", payload, format, stage, mn, md, nbytes)
    end
end

function main(dir, runs)
    csv = joinpath(dir, "results.csv")
    files = sort(filter(f -> endswith(f, ".cs.wire"), readdir(dir)))
    isempty(files) && error("no *.cs.wire files in $dir (run the C# bench's encode step first)")
    println("Julia $(VERSION), $(Threads.nthreads()) threads")
    # The first format's decoded value of each payload, to check the other formats decode the same.
    first_decoded = Dict{String,Any}()
    ok = true
    for f in files
        payload, format = split(f, '.')[1:2]
        bytes = read(joinpath(dir, f))

        if format == "binary"
            # Already bytes: no String step (the HTTP server's request body is a Vector{UInt8}).
            report(csv, payload, format, "jl_from_bytes", [0.0], length(bytes))
            t_dec, x = timeit(_ -> decode_binary(bytes), runs)
            report(csv, payload, format, "jl_decode", t_dec, length(bytes))
            t_enc, reply = timeit(_ -> encode_binary(x), runs)
        else
            # String(v) takes over v's memory, so each run gets a fresh copy (not timed).
            t_str, s = timeit(String, runs; setup=() -> copy(bytes))
            report(csv, payload, format, "jl_from_bytes", t_str, length(bytes))
            t_dec, x = timeit(_ -> decode_from_xl(s), runs)
            report(csv, payload, format, "jl_decode", t_dec, length(bytes))
            t_enc, reply = timeit(_ -> encode_for_xl(x), runs)
        end
        report(csv, payload, format, "jl_encode", t_enc, sizeof(reply))
        println("   decoded as ", summary(x))

        if haskey(first_decoded, payload)
            if typeof(x) == typeof(first_decoded[payload]) && isequal(x, first_decoded[payload])
                println("   same value as the other format decoded")
            else
                println("   DIFFERENT VALUE from the other format: ", summary(first_decoded[payload]))
                ok = false
            end
            delete!(first_decoded, payload)
        else
            first_decoded[payload] = x
        end

        write(joinpath(dir, "$payload.$format.jl.wire"), reply)
    end
    ok || error("formats decoded to different values")
end

main(ARGS[1], length(ARGS) > 1 ? parse(Int, ARGS[2]) : 5)
