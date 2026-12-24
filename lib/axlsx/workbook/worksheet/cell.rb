# frozen_string_literal: true

module Axlsx
  # A cell in a worksheet.
  # Cell stores information required to serialize a single worksheet cell to xml. You must provide the Row that the cell belongs to and the cells value. The data type will automatically be determed if you do not specify the :type option. The default style will be applied if you do not supply the :style option. Changing the cell's type will recast the value to the type specified. Altering the cell's value via the property accessor will also automatically cast the provided value to the cell's type.
  # @note The recommended way to generate cells is via Worksheet#add_row
  #
  # @see Worksheet#add_row
  class Cell
    include Axlsx::OptionsParser

    # @param [Row] row The row this cell belongs to.
    # @param [Any] value The value associated with this cell.
    # @option options [Symbol] type The intended data type for this cell. If not specified the data type will be determined internally based on the value provided.
    # @option options [Integer] style The index of the cellXfs item to be applied to this cell. If not specified, the default style (0) will be applied.
    # @option options [String] font_name
    # @option options [Integer] charset
    # @option options [String] family
    # @option options [Boolean] b
    # @option options [Boolean] i
    # @option options [Boolean] strike
    # @option options [Boolean] outline
    # @option options [Boolean] shadow
    # @option options [Boolean] condense
    # @option options [Boolean] extend
    # @option options [Boolean] u
    # @option options [Symbol] vertAlign must be one of :baseline, :subscript, :superscript
    # @option options [Integer] sz
    # @option options [String] color an 8 letter rgb specification
    # @option options [Number] formula_value The value to cache for a formula cell.
    # @option options [Symbol] scheme must be one of :none, major, :minor
    # @option options [Boolean] escape_formulas Whether to treat values starting with an equals
    #   sign as formulas or as literal strings. Allowing user-generated data to be interpreted as
    #   formulas is a security risk. See https://www.owasp.org/index.php/CSV_Injection for details.
    def initialize(row, value = nil, options = {})
      @row = row
      # Do not use instance vars if not needed to use less RAM
      # And do not call parse_options on frequently used options
      # to get less GC cycles
      type = options.delete(:type) || cell_type_from_value(value)
      self.type = type unless type == :string

      val = options.delete(:style)
      self.style = val unless val.nil? || val == 0
      val = options.delete(:formula_value)
      self.formula_value = val unless val.nil?
      val = options.delete(:escape_formulas)
      self.escape_formulas = val unless val.nil?
      val = options.delete(:secure_formulas)
      self.secure_formulas = val unless val.nil?

      parse_options(options) unless options.empty?

      self.value = value
      value.cell = self if contains_rich_text?
    end

    # this is the cached value for formula cells. If you want the values to render in iOS/Mac OSX preview
    # you need to set this.
    attr_accessor :formula_value

    # An array of available inline styles.
    # TODO change this to a hash where each key defines attr name and validator (and any info the validator requires)
    # then move it out to a module so we can reuse in in other classes.
    # needs to define bla=(v) and bla methods on the class that hook into a
    # set_attr method that kicks the supplied validator and updates the instance_variable
    # for the key
    INLINE_STYLES = [:value, :type, :font_name, :charset,
                     :family, :b, :i, :strike, :outline,
                     :shadow, :condense, :extend, :u,
                     :vertAlign, :sz, :color, :scheme].freeze

    # An array of valid cell types
    CELL_TYPES = [:date, :time, :float, :integer, :richtext,
                  :string, :boolean, :iso_8601, :text].freeze

    # A regular expression to match the alpha(column)numeric(row) reference of a cell
    CELL_REFERENCE_REGEX = /([A-Z]+)([0-9]+)/.freeze

    # The index of the cellXfs item to be applied to this cell.
    # @return [Integer]
    # @see Axlsx::Styles
    def style
      defined?(@style) ? @style : 0
    end

    # Returns the effective style index for serialization, accounting for quotePrefix
    # when secure_formulas is enabled for cells with dangerous prefixes.
    # @return [Integer]
    def effective_style_index
      if needs_quote_prefix?
        styles.quote_prefix_style_for(style)
      else
        style
      end
    end

    # Pre-frozen strings for common style indices
    STYLE_STRINGS = (0...64).map { |i| i.to_s.freeze }.freeze
    private_constant :STYLE_STRINGS

    # Internal
    def style_str
      idx = effective_style_index
      STYLE_STRINGS[idx] || idx.to_s
    end

    attr_accessor :raw_style

    # The index of the cellXfs item to be applied to this cell.
    # @param [Hash] style
    # @see Axlsx::Styles
    def add_style(style)
      self.raw_style ||= {}

      new_style = Axlsx.hash_deep_merge(raw_style, style)

      all_edges = [:top, :right, :bottom, :left]

      if !raw_style[:border].nil? && !style[:border].nil?
        border_at = (raw_style[:border][:edges] || all_edges) + (style[:border][:edges] || all_edges)
        new_style[:border][:edges] = border_at.uniq.sort
      elsif !style[:border].nil?
        new_style[:border] = style[:border]
      end

      self.raw_style = new_style

      wb = row.worksheet.workbook

      wb.styled_cells << self
    end

    # The row this cell belongs to.
    # @return [Row]
    attr_reader :row

    # The cell's data type.
    # Changing the type for a cell will recast the value into that type. If no type option is specified in the constructor, the type is
    # automatically determed.
    # @see Cell#cell_type_from_value
    # @return [Symbol] The type of data this cell's value is cast to.
    # @raise [ArgumentError] Cell.type must be one of [:date, time, :float, :integer, :string, :boolean]
    # @note
    #  If the value provided cannot be cast into the type specified, type is changed to :string and the following logic is applied.
    #   :string to :integer or :float, type conversions always return 0 or 0.0
    #   :string, :integer, or :float to :time conversions always return the original value as a string and set the cells type to :string.
    #  No support is currently implemented for parsing time strings.
    def type
      defined?(@type) ? @type : :string
    end

    # @see type
    def type=(v)
      RestrictionValidator.validate :cell_type, CELL_TYPES, v
      @type = v
      self.value = @value unless !defined?(@value) || @value.nil?
    end

    # Whether to treat values starting with an equals sign as formulas or as literal strings.
    # Allowing user-generated data to be interpreted as formulas is a security risk.
    # See https://www.owasp.org/index.php/CSV_Injection for details.
    # @return [Boolean]
    def escape_formulas
      defined?(@escape_formulas) ? @escape_formulas : row.worksheet.escape_formulas
    end

    # Sets whether to treat values starting with an equals sign as formulas or as literal strings.
    # @param [Boolean] value The value to set.
    def escape_formulas=(value)
      Axlsx.validate_boolean(value)
      @escape_formulas = value
    end

    # Whether to apply quotePrefix protection to cells starting with dangerous formula prefixes.
    # Falls back to the worksheet setting if not explicitly set on the cell.
    # @return [Boolean]
    def secure_formulas
      defined?(@secure_formulas) ? @secure_formulas : row.worksheet.secure_formulas
    end

    # Sets whether to apply quotePrefix protection to dangerous formula prefixes.
    # @param [Boolean] value The value to set.
    def secure_formulas=(value)
      Axlsx.validate_boolean(value)
      @secure_formulas = value
    end

    # Whether this cell needs quotePrefix protection applied to its style.
    # Returns true when secure_formulas is enabled and the cell value starts with
    # a dangerous prefix (=, +, -, @) that Excel could re-evaluate as a formula.
    # Also checks for leading whitespace before a dangerous prefix.
    # Excludes bullet points ("- text") and plain negative numbers from protection.
    # @return [Boolean]
    def needs_quote_prefix?
      return false unless secure_formulas
      return false unless type == :string || type == :text
      return false if @value.nil? || @value.empty?

      stripped = @value.lstrip
      return false if safe_negative?(stripped)

      stripped.start_with?(FORMULA_PREFIX, *SECONDARY_FORMULA_PREFIXES)
    end

    private

    # A string starting with "-" is safe if it's a bullet point ("- " prefix)
    # or a plain negative number. Numeric values are already excluded by the
    # type check above (axlsx casts them to :integer/:float), but string
    # representations like "-1.5" entered as text are also safe.
    def safe_negative?(string)
      return false unless string.start_with?('-')

      # Bullet point: "- " (dash followed by space)
      return true if string.start_with?('- ')

      # Plain negative number stored as string
      Float(string, exception: false) != nil
    end

    public

    # The value of this cell.
    # @return [String, Integer, Float, Time, Boolean] casted value based on cell's type attribute.
    attr_reader :value

    # @see value
    def value=(v)
      # TODO: consider doing value based type determination first?
      @value = cast_value(v)
    end

    # Indicates that the cell has one or more of the custom cell styles applied.
    # @return [Boolean]
    def is_text_run? # rubocop:disable Naming/PredicatePrefix
      defined?(@is_text_run) && @is_text_run && !contains_rich_text?
    end

    def contains_rich_text?
      type == :richtext
    end

    # Indicates if the cell is good for shared string table
    def plain_string?
      (type == :string || type == :text) && # String typed
        !value.nil? &&
        !value.empty? &&
        !is_text_run? && # No inline styles
        !is_formula? &&
        !is_array_formula?
    end

    # The inline font_name property for the cell
    # @return [String]
    attr_reader :font_name

    # @see font_name
    def font_name=(v)
      set_run_style :validate_string, :font_name, v
    end

    # The inline charset property for the cell
    # As far as I can tell, this is pretty much ignored. However, based on the spec it should be one of the following:
    # 0 ￼ ANSI_CHARSET
    # 1 DEFAULT_CHARSET
    # 2 SYMBOL_CHARSET
    # 77 MAC_CHARSET
    # 128 SHIFTJIS_CHARSET
    # 129 ￼ HANGUL_CHARSET
    # 130 ￼ JOHAB_CHARSET
    # 134 ￼ GB2312_CHARSET
    # 136 ￼ CHINESEBIG5_CHARSET
    # 161 ￼ GREEK_CHARSET
    # 162 ￼ TURKISH_CHARSET
    # 163 ￼ VIETNAMESE_CHARSET
    # 177 ￼ HEBREW_CHARSET
    # 178 ￼ ARABIC_CHARSET
    # 186 ￼ BALTIC_CHARSET
    # 204 ￼ RUSSIAN_CHARSET
    # 222 ￼ THAI_CHARSET
    # 238 ￼ EASTEUROPE_CHARSET
    # 255 ￼ OEM_CHARSET
    # @return [String]
    attr_reader :charset

    # @see charset
    def charset=(v)
      set_run_style :validate_unsigned_int, :charset, v
    end

    # The inline family property for the cell
    # @return [Integer]
    # 1 Roman
    # 2 Swiss
    # 3 Modern
    # 4 Script
    # 5 Decorative
    attr_reader :family

    # @see family
    def family=(v)
      set_run_style :validate_family, :family, v.to_i
    end

    # The inline bold property for the cell
    # @return [Boolean]
    attr_reader :b

    # @see b
    def b=(v)
      set_run_style :validate_boolean, :b, v
    end

    # The inline italic property for the cell
    # @return [Boolean]
    attr_reader :i

    # @see i
    def i=(v)
      set_run_style :validate_boolean, :i, v
    end

    # The inline strike property for the cell
    # @return [Boolean]
    attr_reader :strike

    # @see strike
    def strike=(v)
      set_run_style :validate_boolean, :strike, v
    end

    # The inline outline property for the cell
    # @return [Boolean]
    attr_reader :outline

    # @see outline
    def outline=(v)
      set_run_style :validate_boolean, :outline, v
    end

    # The inline shadow property for the cell
    # @return [Boolean]
    attr_reader :shadow

    # @see shadow
    def shadow=(v)
      set_run_style :validate_boolean, :shadow, v
    end

    # The inline condense property for the cell
    # @return [Boolean]
    attr_reader :condense

    # @see condense
    def condense=(v)
      set_run_style :validate_boolean, :condense, v
    end

    # The inline extend property for the cell
    # @return [Boolean]
    attr_reader :extend

    # @see extend
    def extend=(v)
      set_run_style :validate_boolean, :extend, v
    end

    # The inline underline property for the cell.
    # It must be one of :none, :single, :double, :singleAccounting, :doubleAccounting
    # @return [Boolean]
    # @return [String]
    attr_reader :u

    # @see u
    def u=(v)
      set_run_style :validate_cell_u, :u, v
    end

    # The inline color property for the cell
    # @return [Color]
    attr_reader :color

    # @param [String] v The 8 character representation for an rgb color #FFFFFFFF"
    def color=(v)
      @color = v.is_a?(Color) ? v : Color.new(rgb: v)
      @is_text_run = true
    end

    # The inline sz property for the cell
    # @return [Inteter]
    attr_reader :sz

    # @see sz
    def sz=(v)
      set_run_style :validate_unsigned_int, :sz, v
    end

    # The inline vertical alignment property for the cell
    # this must be one of [:baseline, :subscript, :superscript]
    # @return [Symbol]
    attr_reader :vertAlign

    # @see vertAlign
    def vertAlign=(v)
      RestrictionValidator.validate :cell_vertAlign, [:baseline, :subscript, :superscript], v
      set_run_style nil, :vertAlign, v
    end

    # The inline scheme property for the cell
    # this must be one of [:none, major, minor]
    # @return [Symbol]
    attr_reader :scheme

    # @see scheme
    def scheme=(v)
      RestrictionValidator.validate :cell_scheme, [:none, :major, :minor], v
      set_run_style nil, :scheme, v
    end

    # The Shared Strings Table index for this cell
    # @return [Integer]
    attr_reader :ssti

    # @return [Integer] The index of the cell in the containing row.
    def index
      @row.index(self)
    end

    # @return [String] The alpha(column)numeric(row) reference for this sell.
    # @example Relative Cell Reference
    #   ws.rows.first.cells.first.r #=> "A1"
    def r
      Axlsx.cell_r index, @row.row_index
    end

    # @return [String] The absolute alpha(column)numeric(row) reference for this cell.
    # @example Absolute Cell Reference
    #   ws.rows.first.cells.first.r #=> "$A$1"
    def r_abs
      "$#{CELL_REFERENCE_REGEX.match(r)[1, 2].join('$')}"
    end

    # @return [Integer] The cellXfs item index applied to this cell.
    # @raise [ArgumentError] Invalid cellXfs id if the value provided is not within cellXfs items range.
    def style=(v)
      Axlsx.validate_unsigned_int(v)
      count = styles.cellXfs.size
      raise ArgumentError, "Invalid cellXfs id" unless v < count

      @style = v
    end

    # @return [Array] of x/y coordinates in the sheet for this cell.
    def pos
      [index, row.row_index]
    end

    # Merges all the cells in a range created between this cell and the cell or string name for a cell  provided
    # @see worksheet.merge_cells
    # @param [Cell, String] target The last cell, or str ref for the cell in the merge range
    def merge(target)
      start, stop = if target.is_a?(String)
                      [r, target]
                    elsif target.is_a?(Cell)
                      Axlsx.sort_cells([self, target]).map(&:r)
                    end
      row.worksheet.merge_cells "#{start}:#{stop}" unless stop.nil?
    end

    # Serializes the cell
    # @param [Integer] r_index The row index for the cell
    # @param [Integer] c_index The cell index in the row.
    # @param [String] str The string index the cell content will be appended to. Defaults to empty string.
    # @return [String] xml text for the cell
    def to_xml_string(r_index, c_index, str = +'')
      CellSerializer.to_xml_string r_index, c_index, self, str
    end

    def is_formula? # rubocop:disable Naming/PredicatePrefix
      return false if escape_formulas || secure_formulas

      type == :string && @value.to_s.start_with?(FORMULA_PREFIX)
    end

    def is_array_formula? # rubocop:disable Naming/PredicatePrefix
      return false if escape_formulas || secure_formulas

      type == :string &&
        @value.to_s.start_with?(ARRAY_FORMULA_PREFIX) &&
        @value.to_s.end_with?(ARRAY_FORMULA_SUFFIX)
    end

    # returns the absolute or relative string style reference for
    # this cell.
    # @param [Boolean] absolute -when false a relative reference will be
    # returned.
    # @return [String]
    def reference(absolute = true)
      absolute ? r_abs : r
    end

    # Creates a defined name in the workbook for this cell.
    def name=(label)
      row.worksheet.workbook.add_defined_name "#{row.worksheet.name}!#{r_abs}", name: label
      @name = label
    end

    # returns the name of the cell
    attr_reader :name

    # Attempts to determine the correct width for this cell's content
    # @return [Float]
    def autowidth
      return if value.nil? || is_formula?

      if contains_rich_text?
        string_width('', font_size) + value.autowidth
      elsif styles.cellXfs[style].alignment && styles.cellXfs[style].alignment.wrap_text
        max_width = 0
        value.to_s.split(/\r?\n/).each do |line|
          width = string_width(line, font_size)
          max_width = width if width > max_width
        end
        max_width
      else
        string_width(value, font_size)
      end
    end

    # Returns the sanitized value
    # TODO: find a better way to do this as it accounts for 30% of
    # processing time in benchmarking...
    # @return [String] The sanitized value
    def clean_value
      if (type == :string || type == :text) && !Axlsx.trust_input
        Axlsx.sanitize(::CGI.escapeHTML(@value.to_s))
      else
        @value.to_s
      end
    end

    private

    def styles
      row.worksheet.styles
    end

    # Returns the width of a string according to the current style
    # This is still not perfect...
    #  - scaling is not linear as font sizes increase
    def string_width(string, font_size)
      font_scale = font_size / row.worksheet.workbook.font_scale_divisor
      (string.to_s.size + 3) * font_scale
    end

    # we scale the font size if bold style is applied to either the style font or
    # the cell itself. Yes, it is a bit of a hack, but it is much better than using
    # imagemagick and loading metrics for every character.
    def font_size
      return sz if sz

      font = styles.fonts[styles.cellXfs[style].fontId] || styles.fonts[0]
      font.b || (defined?(@b) && @b) ? (font.sz * row.worksheet.workbook.bold_font_multiplier) : font.sz
    end

    # Utility method for setting inline style attributes
    def set_run_style(validator, attr, value)
      return unless INLINE_STYLES.include?(attr.to_sym)

      Axlsx.send(validator, value) unless validator.nil?
      instance_variable_set :"@#{attr}", value
      @is_text_run = true
    end

    # @see ssti
    def ssti=(v)
      Axlsx.validate_unsigned_int(v)
      @ssti = v
    end

    # Determines the cell type based on the cell value.
    # @note This is only used when a cell is created but no :type option is specified, the following rules apply:
    #   1. If the value is an instance of Date, the type is set to :date
    #   2. If the value is an instance of Time, the type is set to :time
    #   3. If the value is an instance of TrueClass or FalseClass, the type is set to :boolean
    #   4. Integer values use :integer; other numeric types use regular expression matching.
    #   5. Anything that does not meet either of the above is determined to be :string.
    # @return [Symbol] The determined type
    def cell_type_from_value(v)
      case v
      when nil
        :string
      when Integer
        :integer
      when Float
        if !v.finite?
          :string
        elsif v == 0.0 || v.abs >= 1e-307
          :float
        else
          cell_type_from_string(v, v.to_s)
        end
      when String
        b = v.getbyte(0)
        if b.nil? || b > 57 || b < 43 || b == 44 || b == 47
          :string
        else
          cell_type_from_string(v, v)
        end
      when TrueClass, FalseClass
        :boolean
      when Date
        :date
      when Time
        :time
      when RichText
        :richtext
      else
        cell_type_from_string(v, v.to_s)
      end
    end

    def cell_type_from_string(v, string)
      if !string.ascii_only?
        # Matching the US-ASCII regexps below against non-ASCII text recompiles them for each change of encoding
        :string
      elsif v.respond_to?(:to_i) && Axlsx::NUMERIC_REGEX.match?(string)
        :integer
      elsif v.respond_to?(:to_f) && (Axlsx::SAFE_FLOAT_REGEX.match?(string) || ((matchdata = MAYBE_FLOAT_REGEX.match(string)) && matchdata[:exp].to_i.between?(Float::MIN_10_EXP, Float::MAX_10_EXP)))
        :float
      elsif Axlsx::ISO_8601_REGEX.match?(string)
        :iso_8601
      else # rubocop:disable Lint/DuplicateBranch
        :string
      end
    end

    # Cast the value into this cells data type.
    # @note
    #   About Time - Time in OOXML is *different* from what you might expect. The history as to why is interesting, but you can safely assume that if you are generating docs on a mac, you will want to specify Workbook.1904 as true when using time typed values.
    # @see Axlsx#date1904
    def cast_value(v)
      return v if v.nil? || v.is_a?(RichText)

      case type
      when :date
        self.style = STYLE_DATE if style == 0
        if !v.is_a?(Date) && v.respond_to?(:to_date)
          v.to_date
        else
          v
        end
      when :time
        self.style = STYLE_DATE if style == 0
        if !v.is_a?(Time) && v.respond_to?(:to_time)
          v.to_time
        else
          v
        end
      when :float
        v.to_f
      when :integer
        v.to_i
      when :boolean
        v ? 1 : 0
      when :iso_8601
        # consumer is responsible for ensuring the iso_8601 format when specifying this type
        v
      else
        v.to_s
      end
    end
  end
end
