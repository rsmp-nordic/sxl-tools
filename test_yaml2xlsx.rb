require 'minitest/autorun'
require 'open3'
require 'tmpdir'
require 'rubyXL'

class TestYaml2xlsx < Minitest::Test
  def test_yaml_inputs
    Dir.mktmpdir do |dir|
      template = File.join(dir, "template.xlsx")
      system("python3", File.join(__dir__, "create_template.py"), "--output", template, exception: true)
      convert = lambda do |sxl, site|
        File.write(File.join(dir, "sxl.yaml"), sxl)
        File.write(File.join(dir, "site.yaml"), site)
        Open3.capture3(RbConfig.ruby, File.join(__dir__, "yaml2xlsx.rb"),
                       "--sxl", "sxl.yaml", "--site", "site.yaml",
                       "--template", template, "--stdout", chdir: dir, binmode: true)
      end

      sxl = <<~YAML
        meta: {version: '1.1'}
        objects: {Detector: {}}
      YAML
      site = <<~YAML
        sites:
          A:
            objects:
              Detector:
                D1: {componentId: '1'}
      YAML
      stdout, stderr, status = convert.call(sxl, site)
      assert status.success?, stderr
      workbook = RubyXL::Parser.parse_buffer(stdout)
      assert_equal "1.1", workbook["Version"][20][1].value
      assert_equal "A", workbook["Objects"][1][1].value

      [
        [sxl, sxl, /--site.*sites/],
        [site, site, /--sxl.*meta/],
        ["meta: {}", site, /--sxl.*objects/],
        [sxl, "sites: {A: {components: {}}}", /--site.*A.*objects/],
        [sxl, "sites: {A: {objects: {Lamp: {}}}}", /--site.*Lamp/],
        [sxl, "sites: [", /--site/],
        ["", site, /--sxl.*mapping/],
        ["meta: {}\nobjects: {Detector: []}", site, /--sxl.*Detector/],
        [sxl, "sites: {A: {objects: {Detector: []}}}", /--site.*Detector/],
      ].each do |input, config, expected|
        stdout, stderr, status = convert.call(input, config)
        refute status.success?
        assert_empty stdout
        assert_match expected, stderr
        refute_match /NoMethodError|SyntaxError/, stderr
      end
    end
  end
end
