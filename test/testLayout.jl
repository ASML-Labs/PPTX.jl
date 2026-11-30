using PPTX
using Test

@testset "PPTX Layout names listing" begin
    layoutmap = PPTX.list_layoutnames()
    @test length(keys(layoutmap)) == 11    
    @test layoutmap["Vertical Title and Text"] == 11
end

@testset "PPTX master and layout names listing" begin
    template_path = joinpath(PPTX.TEMPLATE_DIR, "two-masters.pptx")
    mastermap = PPTX.list_masternames(template_path)

    @test length(mastermap) == 2
    @test sort(collect(values(mastermap))) == [1, 2]

    # Each master has its own layout numbering and can be selected by either
    # its numeric identifier or its name.
    for (master_name, master_id) in mastermap
        layouts_by_id = PPTX.list_layoutnames(template_path; master=master_id)
        layouts_by_name = PPTX.list_layoutnames(template_path; master=master_name)

        @test layouts_by_name == layouts_by_id
        @test length(layouts_by_id) == 11
        @test collect(values(layouts_by_id)) == collect(1:11)
    end
end

@testset "PPTX Layout names writing" begin
    pres = Presentation()
    s2 = Slide(; layout="Comparison")
    push!(pres, s2)
    s3 = Slide(; layout="Section Header")
    push!(pres, s3)

    @test pres.slides[2].layout == "Comparison"
    @test pres.slides[3].layout == "Section Header"

    mktempdir() do tmpdir
        filename = "testfile-layout"
        output_pptx = abspath(joinpath(tmpdir, "$filename.pptx"))
        PPTX.write(output_pptx, pres; open_ppt=false)
    end

    @test pres.slides[2].layout == 5
    @test pres.slides[3].layout == 3
end

@testset "PPTX Layout not defined" begin

    @testset "Number not defined" begin
        pres = Presentation()
        s2 = Slide(; layout=12)
        push!(pres, s2)

        mktempdir() do tmpdir
            filename = "testfile-layout_number_not_defined"
            output_pptx = abspath(joinpath(tmpdir, "$filename.pptx"))
            err_msg = "Slide layout number 12 not defined in the template"
            @test_throws ErrorException(err_msg)  PPTX.write(output_pptx, pres; open_ppt=false)
        end
    end

    @testset "Name not defined" begin
        pres = Presentation()
        s2 = Slide(; layout="Three Content")
        push!(pres, s2)

        mktempdir() do tmpdir
            filename = "testfile-layout_name_not_defined"
            output_pptx = abspath(joinpath(tmpdir, "$filename.pptx"))
            err_msg = "Slide layout name Three Content not defined in the template"
            @test_throws ErrorException(err_msg)  PPTX.write(output_pptx, pres)
        end
    end

end
