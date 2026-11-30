# used in Presentation to set all slide sizes
struct SlideSize
    x::Int # EMUs
    y::Int # EMUs
end

# default slide size
function SlideSize()
    return SlideSize(inch_to_emu(13.333), inch_to_emu(7.5))
end

"""
```julia
Slide(
    shapes::Vector{AbstractShape}=AbstractShape[];
    title::String="",
    layout::Union{Int,String}=1,
    master::Union{Int,String}=1,
)
```

* `shapes::Vector{AbstractShape}` shapes to add to the PowerPoint, can also be pushed afterwards
* `title::String` title text placed inside the title textbox found in the slide layout
* `layout::Union{Int,String}` which slide layout to use. Numeric layout numbers are local to the selected master; use `list_layoutnames(; master=...)` to inspect them.
* `master::Union{Int,String}` the slide master to use, selected by its numeric identifier or name. Defaults to `1`.

Make a Slide for a powerpoint Presentation.

You can `push!` any `AbstractShape` types into this slide, such as a `TextBox` or `Picture`.

# Examples
```julia
julia> using PPTX

julia> slide = Slide(; title="Hello Title", layout=2)
Slide("Hello Title", PPTX.AbstractShape[], 0, 2)

julia> slide = Slide(; title="Hello Title", master="Corporate", layout="Title and Content")

julia> text = TextBox("Hello world!")
TextBox
 content is "Hello world!"
 offset_x is 1800000 EMUs
 offset_y is 1800000 EMUs
 size_x is 1440000 EMUs
 size_y is 1080000 EMUs

julia> push!(slide, text);

julia> slide
Slide("Hello Title", PPTX.AbstractShape[TextBox], 0, 2)

```
"""
mutable struct Slide
    title::String
    shapes::Vector{AbstractShape}
    rid::Int
    layout::Union{Int,String}
    slide_nr::Int
    master::Union{Int,String}
    function Slide(
        title::String,
        shapes::Vector{<:AbstractShape},
        rid::Int=0,
        layout::Union{Int,String}=DEFAULT_SLIDE_LAYOUT,
        slide_nr::Int=0,
        master::Union{Int,String}=1
    )
        slide = new(title, AbstractShape[], rid, layout, slide_nr, master)
        for shape in shapes
            push!(slide, shape)
        end
        return slide
    end
end
shapes(s::Slide) = s.shapes
rid(s::Slide) = s.rid
slide_nr(s::Slide) = s.slide_nr
Slide(shapes::Vector{<:AbstractShape}; kwargs...) = Slide(; shapes=shapes, kwargs...)

function Slide(;
    title::String="",
    shapes::Vector{<:AbstractShape}=AbstractShape[],
    rid::Int=0,
    layout::Union{Int,String}=DEFAULT_SLIDE_LAYOUT,
    slide_nr::Int=0,
    master::Union{Int,String}=1
)
    return Slide(title, shapes, rid, layout, slide_nr, master)
end

function new_rid(slide::Slide)
    # When there is no rid shapes the new rid should be 2
    if isempty(slide.shapes)
        return 2
    else # default 2, or it should be the at least 1 bigger than the shape with the higest rid
        return max(2, maximum(rid.(shapes(slide))) + 1)
    end
end

slide_fname(s::Slide) = "slide$(s.slide_nr).xml"

function Base.push!(slide::Slide, shape::AbstractShape)
    if has_rid(shape)
        push!(shapes(slide), set_rid(shape, new_rid(slide)))
    else
        push!(shapes(slide), shape)
    end
end

function Base.push!(slide::Slide, layout::GridLayout)
    next_rid = new_rid(slide)
    updated_entries = Tuple{AbstractShape,UnitRange{Int},UnitRange{Int}}[]
    for (shape, row_range, col_range) in layout._entries
        if has_rid(shape)
            shape = set_rid(shape, next_rid)
            next_rid += 1
        end
        push!(updated_entries, (shape, row_range, col_range))
    end
    layout._entries = updated_entries
    return push!(shapes(slide), layout)
end

function update_relationship!(relationship_map::Dict, original_shape::AbstractShape, updated_shape::AbstractShape)
    if has_rid(original_shape) && haskey(relationship_map, original_shape)
        relationship_map[updated_shape] = relationship_map[original_shape]
    end
    return nothing
end

function make_xml_shapes(
    shape::AbstractShape,
    start_id::Int,
    relationship_map::Dict,
    slide_size::SlideSize,
)
    return Any[make_xml(shape, start_id, relationship_map)]
end

function make_xml_shapes(
    layout::GridLayout,
    start_id::Int,
    relationship_map::Dict,
    slide_size::SlideSize
)
    xml_nodes = Any[]
    current_id = start_id
    for (shape, row_range, col_range) in layout._entries
        geom = gridlayout_geometry(layout, row_range, col_range, slide_size.x, slide_size.y)
        geom = geometry_in_span(shape, geom, layout.keepratio)
        shape_updated = set_geometry(shape, geom)
        update_relationship!(relationship_map, shape, shape_updated)
        push!(xml_nodes, make_xml(shape_updated, current_id, relationship_map))
        current_id += 1
    end
    return xml_nodes
end

function make_slide(
    s::Slide,
    relationship_map::Dict = slide_relationship_map(s);
    slide_size::SlideSize = SlideSize(),
)::AbstractDict
    xml_slide = OrderedDict("p:sld" => main_attributes())

    spTree = init_sptree()
    next_id = 2
    for shape in shapes(s)
        xml_shapes = make_xml_shapes(shape, next_id, relationship_map, slide_size)
        append!(spTree["p:spTree"], xml_shapes)
        next_id += length(xml_shapes)
    end

    push!(xml_slide["p:sld"], OrderedDict("p:cSld" => [spTree]))
    return xml_slide
end

# spTree means 'shape tree' I guess
function init_sptree()::AbstractDict
    return Dict(
        "p:spTree" => Any[
            Dict(
                "p:nvGrpSpPr" => [
                    OrderedDict(
                        "p:cNvPr" =>
                            [OrderedDict("id" => "1"), OrderedDict("name" => "")],
                    ),
                    OrderedDict("p:cNvGrpSpPr" => missing),
                    OrderedDict("p:nvPr" => missing),
                ],
            ),
            Dict(
                "p:grpSpPr" => OrderedDict(
                    "a:xfrm" => [
                        OrderedDict(
                            "a:off" => [OrderedDict("x" => "0"), OrderedDict("y" => "0")],
                        ),
                        OrderedDict(
                            "a:ext" => [OrderedDict("cx" => "0"), OrderedDict("cy" => "0")],
                        ),
                        OrderedDict(
                            "a:chOff" => [OrderedDict("x" => "0"), OrderedDict("y" => "0")],
                        ),
                        OrderedDict(
                            "a:chExt" => [
                                OrderedDict("cx" => "0"),
                                OrderedDict("cy" => "0"),
                            ],
                        ),
                    ],
                ),
            ),
        ],
    )
end

function type_schema(s::Slide)
    return "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
end

function relationship_xml(s::Slide, r_id::Integer)
    return Dict(
        "Relationship" => [
            Dict("Id" => "rId$r_id"),
            Dict("Type" => type_schema(s)),
            Dict("Target" => slide_fname(s)),
        ],
    )
end

function type_schema(url::String)
    return "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
end

# <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://github.com/ASML-Labs/PPTX.jl" TargetMode="External"/>
function relationship_xml(url::AbstractString, r_id::Integer)
    return Dict(
        "Relationship" => [
            Dict("Id" => "rId$r_id"),
            Dict("Type" => type_schema(url)),
            Dict("Target" => string(url)),
            Dict("TargetMode" => "External")
        ],
    )
end

get_nested_shapes(shape::AbstractShape) = (shape,)

function get_nested_shapes(layout::GridLayout)
    nested = AbstractShape[]
    for (shape, _, _) in layout._entries
        append!(nested, get_nested_shapes(shape))
    end
    return nested
end

function slide_relationship_map(s::Slide)
    d = Dict{Union{Slide, AbstractShape, AbstractString}, Int}()
    r_id = 1 # first rid is reserved by slideLayout
    for shape in shapes(s)
        for nested_shape in get_nested_shapes(shape)
            if has_rid(nested_shape) && !haskey(d, nested_shape)
                r_id += 1
                d[nested_shape] = r_id
            elseif has_hyperlink(nested_shape) && !haskey(d, nested_shape.hlink)
                r_id += 1
                d[nested_shape.hlink] = r_id
            end
        end
    end
    return d
end

function make_slide_relationships(s::Slide, relationship_map::Dict = slide_relationship_map(s))::AbstractDict
    xml_slide_rels = OrderedDict("Relationships" => Dict[])
    push!(
        xml_slide_rels["Relationships"],
        OrderedDict(
            "xmlns" => "http://schemas.openxmlformats.org/package/2006/relationships"
        ),
    )
    push!(
        xml_slide_rels["Relationships"],
        OrderedDict(
            "Relationship" => OrderedDict(
                "Id" => "rId1",
                "Type" => "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
                "Target" => "../slideLayouts/slideLayout$(s.layout).xml",
            ),
        ),
    )
    used_r_ids = [1]
    for shape in shapes(s)
        for nested_shape in get_nested_shapes(shape)
            r_id = 1
            if has_rid(nested_shape)
                r_id = relationship_map[nested_shape]
                r_shape = nested_shape
            end
            if has_hyperlink(nested_shape)
                r_id = relationship_map[nested_shape.hlink]
                r_shape = nested_shape.hlink
            end
            if r_id ∉ used_r_ids
                push!(xml_slide_rels["Relationships"], relationship_xml(r_shape, r_id))
                push!(used_r_ids, r_id)
            end
            # For a video 2 extra relationships are defined: an extra video link and a thumbnail
            if nested_shape isa Video
                r_id += 1
                push!(xml_slide_rels["Relationships"], relationship_xml(nested_shape, r_id; it = 1))
                push!(used_r_ids, r_id)
                r_id += 1
                push!(xml_slide_rels["Relationships"], relationship_xml(picture_thumbnail(thumbnail_name(nested_shape)), r_id))
                push!(used_r_ids, r_id)
            end
        end
    end
    return xml_slide_rels
end
