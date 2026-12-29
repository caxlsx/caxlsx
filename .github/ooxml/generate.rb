# frozen_string_literal: true

require 'axlsx'

# Exercise the font order and default worksheet zoom settings from #436.
package = Axlsx::Package.new
workbook = package.workbook
header = workbook.styles.add_style(sz: 16, b: true, alignment: { horizontal: :center })
workbook.add_worksheet(name: 'Example') do |sheet|
  sheet.add_row ['Example'], style: header
end
package.serialize(ARGV.fetch(0))
