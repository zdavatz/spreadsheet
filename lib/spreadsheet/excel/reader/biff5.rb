module Spreadsheet
  module Excel
    class Reader
      ##
      # This Module collects reader methods such as read_string that are specific to
      # Biff5.  This Module is likely to be expanded as Support for older Versions
      # of Excel grows.
      module Biff5
        ##
        # Read a String of 8-bit Characters
        def read_string work, count_length = 1
          # Offset    Size  Contents
          #      0  1 or 2  Length of the string (character count, ln)
          # 1 or 2      ln  Character array (8-bit characters)
          fmt = (count_length == 1) ? "C" : "v"
          length, = work.unpack fmt
          work[count_length, length]
        end

        ##
        # Read a note. The text is in the record itself, there is no author.
        def read_note worksheet, work, pos, len
          # Offset  Size  Contents
          #      0     2  Index to row, always 0xffff in the second and any later part
          #               of a long text
          #      2     2  Index to column
          #      4     2  Size of the whole text, or of this part of a long text
          #      6  var.  Character array (8-bit characters), up to 2048 characters
          row, col, _ = work.unpack "v3"
          text = client work[6..], @workbook.encoding
          if row == 0xffff
            @note_text&.concat text
          else
            @note_text = text
            worksheet.add_note row, col, @note_text
          end
        end

        def read_range_address_list work, len
          # Cell range address, BIFF2-BIFF5:
          # Offset  Size  Contents
          # 0       2     Index to first row
          # 2       2     Index to last row
          # 4       1     Index to first column
          # 5       1     Index to last column
          #
          results = []
          return results if len < 2
          count = work[0..1].unpack1("v")
          offset = 2
          count.times do |i|
            results << work[offset...offset + 6].unpack("v2c2")
            offset += 6
          end
          results
        end
      end
    end
  end
end
