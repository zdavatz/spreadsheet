#!/usr/bin/env ruby

require "test/unit"
require "open3"
require "rbconfig"

module Spreadsheet
  class TestExcelCompatibility < Test::Unit::TestCase
    LIB = File.expand_path("../lib", File.dirname(__FILE__))

    def test_write_url__format
      assert_equal "link https://example.com 700", run_script(<<~'RUBY')
        link = sheet.write_url 0, 0, "https://example.com", "link", format
        raise "expected a Link" unless link.is_a? Spreadsheet::Link
        io = StringIO.new
        book.write io
        io.rewind
        row = Spreadsheet.open(io).worksheet(0).row(0)
        print "#{row[0]} #{row[0].url} #{row.format(0).font.weight}"
      RUBY
    end

    def test_write_url__without_format
      assert_equal "https://example.com bold", run_script(<<~'RUBY')
        sheet.row(0).set_format 0, format
        sheet.write_url 0, 0, "https://example.com"
        print "#{sheet[0, 0]} #{sheet.row(0).format(0).font.weight}"
      RUBY
    end

    private

    ##
    # The compatibility layer redefines methods of Worksheet, so load it in a
    # process of its own to keep it out of the other tests.
    def run_script script
      setup = <<~RUBY
        require "stringio"
        require "spreadsheet/excel"
        book = Spreadsheet::Workbook.new
        sheet = book.create_worksheet
        format = Spreadsheet::Format.new weight: :bold
      RUBY
      out, err, status = Open3.capture3 RbConfig.ruby, "-I", LIB, "-e", setup + script
      assert status.success?, err
      out
    end
  end
end
