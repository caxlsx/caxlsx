## Description

Set `p.use_autowidth = false` to skip calculating widths from cell contents.

Set `p.use_best_fit = false` to turn off the Excel best fit flag while keeping
calculated or explicit column widths. This option defaults to `true` and
applies to all sheets when writing the workbook.

## Code

```ruby
require 'axlsx'

p = Axlsx::Package.new
p.use_autowidth = false

wb = p.workbook

wb.add_worksheet(name: 'Basic Worksheet') do |sheet|
  sheet.add_row ['oh look! no autowidth']
end

p.serialize 'no_autowidth_example.xlsx'
```

## Output

![Output](images/no_autowidth_example.png "Output")
