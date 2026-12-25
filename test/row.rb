#!/usr/bin/env ruby
# TestRow -- Spreadsheet -- 08.01.2009 -- hwyss@ywesee.com

$: << File.expand_path("../../lib", File.dirname(__FILE__))

require "test/unit"
require "spreadsheet"

module Spreadsheet
  class TestRow < Test::Unit::TestCase
    def setup
      @workbook = Excel::Workbook.new
      @worksheet = Excel::Worksheet.new
      @workbook.add_worksheet @worksheet
    end

    def test_formatted
      row = Row.new @worksheet, 0, [nil, 1]
      assert_equal 2, row.formatted.size
      row.set_format 3, Format.new
      assert_equal 4, row.formatted.size
    end

    def test_array_methods_update_worksheet
      changes = {
        :<< => ->(row) { row << 3 },
        :append => ->(row) { row.append 3 },
        :collect! => ->(row) { row.collect!(&:to_s) },
        :compact! => ->(row) { row.compact! },
        :delete_at => ->(row) { row.delete_at 0 },
        :filter! => ->(row) { row.filter! { |cell| cell } },
        :flatten! => ->(row) { row.flatten! },
        :keep_if => ->(row) { row.keep_if { |cell| cell } },
        :prepend => ->(row) { row.prepend 3 },
        :rotate! => ->(row) { row.rotate! },
        :select! => ->(row) { row.select! { |cell| cell } },
        :sort_by! => ->(row) { row.sort_by!(&:to_i) }
      }
      changes.each do |name, change|
        worksheet = Worksheet.new
        row = Row.new worksheet, 0, [2, nil, 1]
        change.call row
        assert_same row, worksheet.rows[0], "#{name} did not update the worksheet"
      end
    end

    def test_concat
      row = Row.new @worksheet, 0, [nil, 1, nil]
      assert_equal [nil, 1, nil], row
      row.concat [2, nil]
      assert_equal [nil, 1, nil, 2, nil], row
      row.concat [3]
      assert_equal [nil, 1, nil, 2, nil, 3], row
      row.concat [nil, 4]
      assert_equal [nil, 1, nil, 2, nil, 3, nil, 4], row
    end
  end
end
