import DefaultApplication

function write_presentation!(w::ZipWriter, p::Presentation, template::ZipBufferReader)
    doc = EzXML.parsexml(zip_readentry(template, "ppt/presentation.xml"))
    append_slides_to_presentation!(doc, p)
    zip_newfile(w, "ppt/presentation.xml"; compress=true)
    print(w, doc)
    zip_commitfile(w)
end

function write_relationships!(w::ZipWriter, p::Presentation, template::ZipBufferReader)
    doc = EzXML.parsexml(zip_readentry(template, "ppt/_rels/presentation.xml.rels"))
    append_slide_relationships!(doc, p)
    zip_newfile(w, "ppt/_rels/presentation.xml.rels"; compress=true)
    print(w, doc)
    zip_commitfile(w)
end

function master_id(template::ZipBufferReader, master::Union{Int,String})
    masternamemap = get_masternamemap(template)
    if master isa Int
        master_path = "ppt/slideMasters/slideMaster$(master).xml"
        master_path in zip_names(template) || error("Slide master number $(master) not defined in the template")
        return master
    end
    haskey(masternamemap, master) || error("Slide master name $(master) not defined in the template")
    return masternamemap[master]
end

function get_layout_master_id(template::ZipBufferReader, layout_id::Int)
    rels_path = "ppt/slideLayouts/_rels/slideLayout$(layout_id).xml.rels"
    rels_path in zip_names(template) || error("Slide layout number $(layout_id) has no relationships in the template")
    rels_doc = EzXML.parsexml(zip_readentry(template, rels_path))
    for node in elements(root(rels_doc))
        if node.name == "Relationship" && occursin("/slideMaster", node["Type"])
            m = match(r"slideMaster(?<id>\d+)\.xml$", node["Target"])
            isnothing(m) || return parse(Int, m[:id])
        end
    end
    error("Slide layout number $(layout_id) has no slide master relationship in the template")
end

function get_layoutnamemap(
    template::ZipBufferReader; master::Union{Int,String}=1
)
    selected_master = master_id(template, master)
    layouts = Tuple{String,Int}[]
    for name in zip_names(template)
        m = match(r"ppt/slideLayouts/slideLayout(?<id>\d*).xml$", name)
        isnothing(m) && continue
        id = parse(Int, m[:id])
        get_layout_master_id(template, id) == selected_master || continue
        doc = EzXML.parsexml(zip_readentry(template, name))
        r = root(doc)
        n = findfirst("//p:cSld", r)
        push!(layouts, (n["name"], id))
    end
    sort!(layouts; by=last)
    layoutnamemap = Dict{String,Int}()
    for (index, (name, _)) in enumerate(layouts)
        # Layout names are not required to be unique within a master.
        get!(layoutnamemap, name, index)
    end
    layoutnamemap
end

function get_layout_id(template::ZipBufferReader, master::Union{Int,String}, layout_nr::Int)
    selected_master = master_id(template, master)
    layout_ids = Int[]
    for name in zip_names(template)
        m = match(r"ppt/slideLayouts/slideLayout(?<id>\d*).xml$", name)
        isnothing(m) && continue
        id = parse(Int, m[:id])
        get_layout_master_id(template, id) == selected_master && push!(layout_ids, id)
    end
    sort!(layout_ids)
    1 <= layout_nr <= length(layout_ids) ||
        error("Slide layout number $(layout_nr) not defined in the template")
    return layout_ids[layout_nr]
end

function layoutnametoint!(slide, layoutmap, template::ZipBufferReader)
    if isa(slide.layout, String)
        haskey(layoutmap, slide.layout) || error("Slide layout name $(slide.layout) not defined in the template")
        slide.layout = get_layout_id(template, slide.master, layoutmap[slide.layout])
    else
        slide.layout = get_layout_id(template, slide.master, slide.layout)
    end
end

"""
    list_layoutnames(template_path = DEFAULT_TEMPLATE_DATA; master::Union{Int,String}=1)

List layout names defined in the selected slide master in the template. The
returned numbers are local to that master and start at `1`.
"""
function list_layoutnames(
    template_path=DEFAULT_TEMPLATE_DATA; master::Union{Int,String}=1
)
    template = ZipBufferReader(read_template(template_path))
    layoutnamemap = get_layoutnamemap(template::ZipBufferReader; master)
    sort!(OrderedDict(layoutnamemap), by = x -> layoutnamemap[x])
end

function get_masternamemap(template::ZipBufferReader)
    masternamemap = Dict{String,Int}()
    for name in zip_names(template)
        m = match(r"ppt/slideMasters/slideMaster(?<id>\d+).xml$", name)
        isnothing(m) && continue
        id = parse(Int, m[:id])
        doc = EzXML.parsexml(zip_readentry(template, name))
        c_sld = findfirst("//p:cSld", root(doc))
        master_name = haskey(c_sld, "name") ? c_sld["name"] : nothing

        # PowerPoint often stores the visible master name on its related theme.
        rels_name = "ppt/slideMasters/_rels/slideMaster$(id).xml.rels"
        if isnothing(master_name) && rels_name in zip_names(template)
            rels_doc = EzXML.parsexml(zip_readentry(template, rels_name))
            theme_rel = nothing
            for node in elements(root(rels_doc))
                if node.name == "Relationship" && occursin("/theme", node["Type"])
                    theme_rel = node
                    break
                end
            end
            if !isnothing(theme_rel)
                theme_path = replace(normpath(joinpath(dirname(name), theme_rel["Target"])), '\\' => '/')
                if theme_path in zip_names(template)
                    theme_doc = EzXML.parsexml(zip_readentry(template, theme_path))
                    theme_root = root(theme_doc)
                    haskey(theme_root, "name") && (master_name = theme_root["name"])
                end
            end
        end

        isnothing(master_name) && (master_name = "Slide Master $id")
        get!(masternamemap, master_name, id)
    end
    masternamemap
end

"""
    list_masternames(template_path = DEFAULT_TEMPLATE_DATA)

List slide master names defined in the template, mapped to their numeric identifiers.
Masters without a name in the template are listed as `Slide Master N`.
"""
function list_masternames(template_path = DEFAULT_TEMPLATE_DATA)
    template = ZipBufferReader(read_template(template_path))
    masternamemap = get_masternamemap(template::ZipBufferReader)
    sort!(OrderedDict(masternamemap), by = x -> masternamemap[x])
end

function write_slides!(w::ZipWriter, p::Presentation, template::ZipBufferReader)
    sz = slide_size(p)
    for slide in slides(p)
        layoutmap = get_layoutnamemap(template; master=slide.master)
        layoutnametoint!(slide, layoutmap, template)

        # write slide
        xml = make_slide(slide; slide_size = sz)
        doc::EzXML.Document = xml_document(xml)
        add_title_shape!(doc, slide, template)
        slide_name = slide_fname(slide)
        zip_write_doc(w, doc, "ppt/slides/$slide_name")

        # write slide relationships
        xml = make_slide_relationships(slide)
        doc = xml_document(xml)
        zip_write_doc(w, doc, "ppt/slides/_rels/$slide_name.rels")
    end
end

function zip_write_doc(w::ZipWriter, doc::EzXML.Document, path::String)
    zip_newfile(w, path; compress=true)
    print(w, doc)
    zip_commitfile(w)
end

function add_title_shape!(doc::EzXML.Document, slide::Slide, template::ZipBufferReader)
    # xpath to find something with an unregistered namespace
    spTree = findfirst("//*[local-name()='p:spTree']", root(doc))
    layout_path = "ppt/slideLayouts/slideLayout$(slide.layout).xml"
    layout_doc = EzXML.parsexml(zip_readentry(template, layout_path))
    title_shape_node = PPTX.get_title_shape_node(layout_doc)
    if !isnothing(title_shape_node)
        PPTX.update_xml_title!(title_shape_node, slide.title)
        new_id = maximum(get_shape_ids(doc))+1
        update_shape_id!(title_shape_node, new_id)
        unlink!(title_shape_node)
        link!(spTree, title_shape_node)
    end
    nothing
end

# default do nothing
copy_shape(w::ZipWriter, shape::AbstractShape) = nothing

# some shapes, like Pictures, are media files that need to be copied/written into the pptx
function write_shapes!(w::ZipWriter, pres::Presentation)
    for slide in slides(pres)
        for shape in shapes(slide)
            copy_shape(w, shape)
        end
    end
end

function update_table_style!(w::ZipWriter, template::ZipBufferReader)
    # minimally we want at least one table style
    table_style_path = "ppt/tableStyles.xml"
    table_style_doc = EzXML.parsexml(zip_readentry(template, table_style_path))
    if has_empty_table_list(table_style_doc)
        zip_newfile(w, table_style_path; compress=true)
        write(w, DEFAULT_TABLE_STYLE_DATA)
        zip_commitfile(w)
    end
    nothing
end

function add_contenttypes!(w::ZipWriter, template::ZipBufferReader, pres::Presentation)
    path = "[Content_Types].xml"
    doc = EzXML.parsexml(zip_readentry(template, path))
    r = root(doc)
    extension_contenttypes = (
        ("emf", "image/x-emf"),
        ("gif", "image/gif"),
        ("jpeg", "image/jpeg"),
        ("jpg", "application/octet-stream"),
        ("png", "image/png"),
        ("svg", "image/svg+xml"),
        ("tif", "application/octet-stream"),
        ("wmf", "image/x-wmf"),
        ("mp4", "video/mp4")
    )
    for extension_contenttype in extension_contenttypes
        ext, ct = extension_contenttype
        # do not add the extension if it is already defined in the template
        isnothing(findfirst(x -> (x.name == "Default" && x["Extension"] == ext), elements(r))) || continue
        addelement!(r, "Default Extension=\"$ext\" ContentType=\"$ct\"")
    end
    for slide in pres.slides
        slide_path = "/ppt/slides/slide$(slide.slide_nr).xml"
        isnothing(findfirst(x -> (x.name == "Override" && x["PartName"] == slide_path), elements(r))) || continue
        slide_ct = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
        addelement!(r, "Override PartName=\"$slide_path\" ContentType=\"$slide_ct\"")
    end
    # Remove content type entries for template slides that aren't in this presentation
    for node in collect(elements(r))
        if node.name == "Override" && occursin(r"^/ppt/slides/slide\d+\.xml$", node["PartName"])
            keep = any(slide -> node["PartName"] == "/ppt/slides/$(slide_fname(slide))", pres.slides)
            keep || unlink!(node)
        end
    end
    zip_newfile(w, path; compress=true)
    prettyprint(w, doc)
    zip_commitfile(w)
end

# Support reading a template from file path or from pre-read file data.
function read_template(template_path::AbstractString)
    template_path = abspath(template_path)
    template_isfile = isfile(template_path)
    if !template_isfile
        error(
            "No file found at template path: $(repr(template_path))",
        )
    end
    read(template_path)
end
read_template(template_data::AbstractVector{UInt8}) = template_data

"""
```julia
Base.write(
    filepath::String,
    p::Presentation;
    overwrite::Bool=false,
    open_ppt::Bool=true,
    template_path::String="no-slides.pptx",
)
```

* `filepath::String` Desired presentation filepath.
* `pres::Presentation` Presentation object to write.
* `overwrite = false` argument for overwriting existing file.
* `open_ppt = true` open powerpoint after it is written.
* `template_path::String` path to a pptx whose masters, layouts, theme, and styling serve as the template. Existing slides in the template are omitted.

# Examples
```
julia> using PPTX

julia> slide = Slide()

julia> text = TextBox("Hello world!")

julia> push!(slide, text)

julia> pres = Presentation()

julia> push!(pres, slide)

julia> write("hello_world.pptx", pres)
```
"""
function Base.write(
    filepath::String,
    p::Presentation;
    overwrite::Bool=false,
    open_ppt::Bool=true,
    template_path::Union{String, Vector{UInt8}}=DEFAULT_TEMPLATE_DATA,
)
    template_reader = ZipBufferReader(read_template(template_path))

    if !endswith(filepath, ".pptx")
        filepath *= ".pptx"
    end

    filepath = abspath(filepath)
    filedir, filename = splitdir(filepath)

    mkpath(filedir)

    if !overwrite && isfile(filepath)
        error(
            "File $(repr(filepath)) already exists use \"overwrite = true\" or a different name to proceed",
        )
    end

    mktemp(filedir) do temp_path, temp_out
        ZipWriter(temp_out; own_io=true) do w
            update_presentation_state!(p, template_reader)
            update_slide_nrs!(p)
            write_relationships!(w, p, template_reader)
            write_presentation!(w, p, template_reader)
            write_slides!(w, p, template_reader)
            write_shapes!(w, p)
            update_table_style!(w, template_reader)
            add_contenttypes!(w, template_reader, p)
            # copy over any files from the template
            # but don't overwrite any files in w
            for i in zip_nentries(template_reader):-1:1
                local name = zip_name(template_reader, i)
                if !endswith(name,"/")
                    # Template slides are intentionally omitted; the output starts with
                    # the slides in `p` while retaining the template's masters/layouts.
                    occursin(r"^ppt/slides/(?:_rels/)?slide\d+\.xml(?:\.rels)?$", name) && continue
                    if !zip_name_collision(w, name)
                        local compress = zip_iscompressed(template_reader, i)
                        zip_data = zip_readentry(template_reader, i)
                        zip_newfile(w, name; compress)
                        write(w, zip_data)
                        zip_commitfile(w)
                    end
                end
            end
        end
        mv(temp_path, filepath; force=overwrite)
    end

    if open_ppt
        try
            DefaultApplication.open(filepath)
        catch err
            @warn "Could not open file $(repr(filepath))"
            bt = backtrace()
            print(sprint(showerror, err, bt))
        end
    end
    return nothing
end
