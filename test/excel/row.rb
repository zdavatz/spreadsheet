#!/usr/bin/env ruby
# Excel::TestRow -- Spreadsheet -- 12.10.2008 -- hwyss@ywesee.com

$: << File.expand_path("../../lib", File.dirname(__FILE__))

require "test/unit"
require "spreadsheet"

module Spreadsheet
  module Excel
    class TestRow < Test::Unit::TestCase
      def setup
        @workbook = Excel::Workbook.new
        @worksheet = Excel::Worksheet.new
        @workbook.add_worksheet @worksheet
      end

      def test_date
        row = Row.new @worksheet, 0, [nil, 27627.6789]
        assert_equal Date.new(1975, 8, 21), row.date(1)
      end

      def test_to_a
        row = Row.new @worksheet, 0, [nil, 1, 27627.6789]
        row.set_format(2, Format.new(number_format: "DD.MM.YYYY"))
        assert_equal [nil, 1, Date.new(1975, 8, 21)], row.to_a
      end

      def test_datetime
        row = Row.new @worksheet, 0, [nil, 27627.765]
        d1 = DateTime.new(1975, 8, 21) + 0.765
        d2 = row.datetime 1
        assert_equal d1, d2
      end

      def test_datetime_with_fractional_seconds
        row = Row.new @worksheet, 0, [40010.5 + 12.345 / 86400, 40010 + 59.9999 / 86400]
        2.times { |idx| row.set_format(idx, Format.new(number_format: "mm:ss.000")) }
        assert_equal DateTime.new(2009, 7, 16, 12, 0, Rational(12345, 1000)), row[0]
        assert_equal DateTime.new(2009, 7, 16, 0, 1), row[1]

        row.set_format(0, Format.new(number_format: "hh:mm:ss"))
        assert_equal DateTime.new(2009, 7, 16, 12, 0, 12), row[0]
      end

      def test_datetime_overflow
        row = Row.new @worksheet, 0, [nil, 40010.6666666666]
        d1 = DateTime.new(2009, 0o7, 16, 16)
        d2 = row.datetime 1
        assert_equal d1, d2
      end
    end
  end
end
