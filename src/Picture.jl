using FileIO, ImageIO, UUIDs

"""
```julia
Picture(source::String; top::Int=0, left::Int=0, size::Int = 40)
```

* `source::String` path of image file
* `top::Int` mm from the top
* `left::Int` mm from the left

Internally the sizes are converted to EMUs.

# Examples
```julia
julia> using PPTX

julia> img = Picture(joinpath(PPTX.ASSETS_DIR, "cauliflower.jpg"))
Picture
 source is "./cauliflower.jpg"
 offset_x is 0 EMUs
 offset_y is 0 EMUs
 size_x is 1440000 EMUs
 size_y is 1475072 EMUs

```

Optionally, you can set the `size_x` and `size_y` manually for filetypes not supported by FileIO, such as SVG.
```julia
julia> using PPTX

julia> img = Picture(joinpath(PPTX.ASSETS_DIR, "julia_logo.svg"); size_x=40, size_y=30)
Picture
 source is "./julia_logo.svg"
 offset_x is 0 EMUs
 offset_y is 0 EMUs
 size_x is 1440000 EMUs
 size_y is 1080000 EMUs

```
"""
struct Picture <: AbstractShape
    source::String
    offset_x::Int
    offset_y::Int
    size_x::Int
    size_y::Int
    rid::Int
    _uuid::String
    function Picture(source::String, offset_x::Int, offset_y::Int, size_x::Int, size_y::Int, rid::Int)
        new(source, offset_x, offset_y, size_x, size_y, rid, string(UUIDs.uuid4()))
    end
    function Picture(source::String, offset_x::Int, offset_y::Int, size_x::Int, size_y::Int, rid::Int, uuid::String)
        new(source, offset_x, offset_y, size_x, size_y, rid, uuid)
    end
end

function Picture(
    source::String;
    top::Real=0,
    left::Real=0,
    offset=(left, top),
    offset_x::Real=offset[1],
    offset_y::Real=offset[2],
    size::Real=40,
    size_x::Real=size,
    size_y::Union{Nothing, Real}=nothing,
    rid::Int=0,
)
    scaled_size_x = Int(round(size_x * _EMUS_PER_MM))
    if isnothing(size_y)
        ratio = image_aspect_ratio(source)
        scaled_size_y = Int(round(scaled_size_x / ratio))
    else
        scaled_size_y = Int(round(size_y * _EMUS_PER_MM))
    end
    return Picture(
        source,
        Int(round(offset_x * _EMUS_PER_MM)),
        Int(round(offset_y * _EMUS_PER_MM)),
        scaled_size_x,
        scaled_size_y,
        rid,
    )
end

function picture_thumbnail(source::String)
    return Picture(source,
    0,
    0,
    100,
    100,
    0,
    "")
end

function set_rid(s::Picture, i::Int)
    return Picture(s.source, s.offset_x, s.offset_y, s.size_x, s.size_y, i)
end

rid(s::Picture) = s.rid
has_rid(s::Picture) = true

function set_geometry(s::Picture, geom::Geometry)
    return Picture(s.source, geom.offset_x, geom.offset_y, geom.size_x, geom.size_y, s.rid, s._uuid)
end

function geometry_in_span(s::Picture, geom::Geometry, keepratio::Bool)
    geometry_in_span(get_geometry(s), geom, keepratio)
end

function _show_string(p::Picture, compact::Bool)
    show_string = "Picture"
    if !compact
        show_string *= "\n source is $(repr(p.source))"
        show_string *= "\n offset_x is $(p.offset_x) EMUs"
        show_string *= "\n offset_y is $(p.offset_y) EMUs"
        show_string *= "\n size_x is $(p.size_x) EMUs"
        show_string *= "\n size_y is $(p.size_y) EMUs"
    end
    return show_string
end

function make_xml(shape::Picture, id::Int, relationship_map::Dict)
    cNvPr = Dict("p:cNvPr" => [Dict("id" => "$id"), Dict("name" => "Picture")])
    cNvPicPr = Dict("p:cNvPicPr" => Dict("a:picLocks" => Dict("noChangeAspect" => "1")))
    nvPr = Dict("p:nvPr" => missing)
    nvPicPr = Dict("p:nvPicPr" => [cNvPr, cNvPicPr, nvPr])

    rel_id = relationship_map[shape]
    blip = Dict("a:blip" => Dict("r:embed" => "rId$rel_id"))
    stretch = Dict("a:stretch" => Dict("a:fillRect" => missing))
    blipFill = Dict("p:blipFill" => [blip, stretch])

    xfrm = Dict(
        "a:xfrm" => [
            Dict(
                "a:off" => [
                    Dict("x" => "$(shape.offset_x)"),
                    Dict("y" => "$(shape.offset_y)"),
                ],
            ),
            Dict(
                "a:ext" =>
                    [Dict("cx" => "$(shape.size_x)"), Dict("cy" => "$(shape.size_y)")],
            ),
        ],
    )
    prstgeom = Dict("a:prstGeom" => [Dict("prst" => "rect"), Dict("a:avLst" => missing)])
    spPr = Dict("p:spPr" => [xfrm, prstgeom])

    return Dict("p:pic" => [nvPicPr, blipFill, spPr])
end

function type_schema(p::Picture)
    return "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
end

function filename(p::Picture)
    source_filename, extension = splitext(splitpath(p.source)[end])
    # `#` is a URI fragment delimiter in relationship targets, so do not let it
    # enter the package part name used by those targets.
    source_filename = replace(source_filename, "#" => "_")
    return "$(source_filename)$(p._uuid)$extension"
end

function relationship_xml(p::Picture, r_id::Integer)
    return Dict(
        "Relationship" => [
            Dict("Id" => "rId$r_id"),
            Dict("Type" => type_schema(p)),
            Dict("Target" => "../media/$(filename(p))"),
        ],
    )
end

function copy_shape(w::ZipWriter, p::Picture)
    dest_path = "ppt/media/$(filename(p))"
    # save any file being written so zip_name_collision is correct.
    zip_commitfile(w) 
    if !zip_name_collision(w, dest_path)
        open(p.source) do io
            zip_newfile(w, dest_path)
            write(w, io)
            zip_commitfile(w)
        end
    end
end

function image_aspect_ratio(path::String)
    if endswith(lowercase(path), ".svg")
        doc = readxml(path)
        r = root(doc)
        m = match(r"(?<height>\d*)", r["height"])
        height = isnothing(m) ? 1 : parse(Float64, m[:height])
        m = match(r"(?<width>\d*)", r["width"])
        width = isnothing(m) ? 1 : parse(Float64, m[:width])
        return width / height
    end
    if endswith(lowercase(path), ".wmf")
        # https://winprotocoldoc.blob.core.windows.net/productionwindowsarchives/MS-WMF/%5bMS-WMF%5d.pdf
        f = read(path)
        # 2.3.2.3 META_PLACEABLE Record 
        key = reinterpret(UInt32, f[1:4])[1]
        iswmf = key == 0x9ac6cdd7
        # 2.2.2.18 Rect Object
        left, top, right, bottom = reinterpret(Int16, f[7:14])
        width = right - left
        height = bottom - top
        iswmf && return width / height
    end
    if endswith(lowercase(path), ".emf")
        # https://winprotocoldoc.blob.core.windows.net/productionwindowsarchives/MS-EMF/%5bMS-EMF%5d.pdf
        f = read(path)
        # 2.3.4.2 EMR_HEADER Record Types
        type = reinterpret(UInt32, f[1:4])[1]
        isemf = type == 0x00000001
        # 2.2.9 Header Object
        left, top, right, bottom = reinterpret(Int32, f[9:24]) # MS-WMF 2.2.2.19
        width = right - left
        height = bottom - top
        isemf && return width / height
    end
    if endswith(lowercase(path), ".webp")
        # avoid decoding: animated WebP crashes WebP.jl
        dims = webp_dimensions(path)
        if !isnothing(dims)
            width, height = dims
            return width / height
        end
    end

    local img
    try
        img = load(path)
    catch e
        if e isa ErrorException && contains(e.msg, "No applicable_loaders found")
            error("Cannot load image to determine aspect ratio, consider setting `size_x` and `size_y` manually.")
        else
            rethrow(e)
        end
    end
    height, width = size(img)
    return width / height
end

# https://developers.google.com/speed/webp/docs/riff_container
function webp_dimensions(path::String)
    header = open(io -> read(io, 30), path)
    length(header) < 30 && return nothing
    (header[1:4] == b"RIFF" && header[9:12] == b"WEBP") || return nothing
    le(bytes) = foldr((b, acc) -> (acc << 8) | UInt32(b), bytes; init=UInt32(0))
    chunk = String(header[13:16])
    if chunk == "VP8X"
        # Extended file format: animation, alpha with lossy, or metadata (ICC/EXIF/XMP).
        # Canvas width-1 and height-1 as 24-bit little-endian.
        width = le(header[25:27]) + 1
        height = le(header[28:30]) + 1
    elseif chunk == "VP8 "
        # Simple file format (lossy). Keyframe start code, then 14-bit width and height.
        header[24:26] == [0x9d, 0x01, 0x2a] || return nothing
        width = le(header[27:28]) & 0x3fff
        height = le(header[29:30]) & 0x3fff
    elseif chunk == "VP8L"
        # Simple file format (lossless), may include alpha.
        # Signature byte, then 14-bit width-1 and height-1.
        header[21] == 0x2f || return nothing
        bits = le(header[22:25])
        width = (bits & 0x3fff) + 1
        height = ((bits >> 14) & 0x3fff) + 1
    else
        return nothing
    end
    (width == 0 || height == 0) && return nothing
    return Int(width), Int(height)
end
