# frozen_string_literal: true

require 'tc_helper'

class TestAxlsx < Minitest::Test
  def setup_wide
    # rubocop:disable-next Layout/HashAlignment
    @wide_test_points = {
      "A3"    =>                              0,
      "Z3"    =>                             25,
      "B3"    =>                              1,
      "AA3"   =>                  (1 * 26) +  0,
      "AAA3"  => (1 * (26**2)) +  (1 * 26) +  0,
      "AAZ3"  => (1 * (26**2)) +  (1 * 26) + 25,
      "ABA3"  => (1 * (26**2)) +  (2 * 26) +  0,
      "BZU3"  => (2 * (26**2)) + (26 * 26) + 20
    }
  end

  def test_cell_range_empty_if_no_cell
    assert_equal("", Axlsx.cell_range([]))
  end

  def test_do_not_trust_input_by_default
    assert_false Axlsx.trust_input
  end

  def test_trust_input_can_be_set_to_true
    # Class variables like this are not reset between test runs, so we have
    # to save and restore the original value manually.
    old = Axlsx.trust_input

    Axlsx.trust_input = true

    assert Axlsx.trust_input

    Axlsx.trust_input = old
  end

  def test_cell_range_relative
    p = Axlsx::Package.new
    ws = p.workbook.add_worksheet
    row = ws.add_row
    c1 = row.add_cell
    c2 = row.add_cell

    assert_equal("A1:B1", Axlsx.cell_range([c2, c1], false))
  end

  def test_cell_range_absolute
    p = Axlsx::Package.new
    ws = p.workbook.add_worksheet name: "Sheet <'>\" 1"
    row = ws.add_row
    c1 = row.add_cell
    c2 = row.add_cell

    assert_equal("'Sheet &lt;''&gt;&quot; 1'!$A$1:$B$1", Axlsx.cell_range([c2, c1], true))
  end

  def test_cell_range_row
    p = Axlsx::Package.new
    ws = p.workbook.add_worksheet
    row = ws.add_row
    row.add_cell
    row.add_cell
    row.add_cell

    assert_equal("A1:C1", Axlsx.cell_range(row, false))
  end

  def test_name_to_indices
    setup_wide

    @wide_test_points.each do |key, value|
      assert_equal(Axlsx.name_to_indices(key), [value, 2])
    end
  end

  def test_col_ref
    setup_wide

    @wide_test_points.each do |key, value|
      assert_equal(Axlsx.col_ref(value), key.gsub(/\d+/, ''))
    end
  end

  def test_row_ref
    assert_equal('1', Axlsx.row_ref(0))
    assert_equal('100', Axlsx.row_ref(99))
  end

  def test_cell_r
    assert_equal('A1', Axlsx.cell_r(0, 0))
    assert_equal('Z26', Axlsx.cell_r(25, 25))
  end

  def test_escape_xml
    assert_equal('Sheet1', Axlsx.escape_xml('Sheet1'))
    assert_equal('Q3 &amp; Q4 &lt;draft&gt;', Axlsx.escape_xml('Q3 & Q4 <draft>'))
    assert_equal('Alice&apos;s &quot;sales&quot;', Axlsx.escape_xml(%(Alice's "sales")))
    assert_equal('&amp;#39;', Axlsx.escape_xml('&#39;'))
    assert_equal('', Axlsx.escape_xml(nil))
  end

  def test_escape_xml_converts_to_utf8
    escaped = Axlsx.escape_xml('Café & co'.encode(Encoding::ISO_8859_1))

    assert_equal('Café &amp; co', escaped)
    assert_equal(Encoding::UTF_8, escaped.encoding)
  end

  def test_escape_xml_rejects_invalid_utf8
    assert_raises(ArgumentError) { Axlsx.escape_xml((+"caf\xE9").force_encoding(Encoding::UTF_8)) }
  end

  def test_coder_is_deprecated
    assert_output(nil, /\[DEPRECATION\] Axlsx\.coder/) do
      assert_raises(LoadError) { Axlsx.coder }
    end
  end

  def test_range_to_a
    assert_equal([['A1', 'B1', 'C1']],                         Axlsx.range_to_a('A1:C1'))
    assert_equal([['A1', 'B1', 'C1'], ['A2', 'B2', 'C2']],     Axlsx.range_to_a('A1:C2'))
    assert_equal([['Z5', 'AA5', 'AB5'], ['Z6', 'AA6', 'AB6']], Axlsx.range_to_a('Z5:AB6'))
  end

  def test_sanitize_frozen_control_stripped
    needs_sanitize = "legit\x08" # Backspace control char

    assert_equal('legit', Axlsx.sanitize(needs_sanitize), 'should strip control chars')
  end

  def test_sanitize_unfrozen_control_stripped
    needs_sanitize = +"legit\x08" # Backspace control char
    sanitized_str = Axlsx.sanitize(needs_sanitize)

    assert_equal('legit', sanitized_str, 'should strip control chars')
    assert_same(sanitized_str, needs_sanitize, 'should preserve object')
  end

  def test_sanitize_unfrozen_no_sanitize
    legit_str = +'legit'
    sanitized_str = Axlsx.sanitize(legit_str)

    assert_equal(sanitized_str, legit_str, 'should preserve value')
    assert_same(sanitized_str, legit_str, 'should preserve object')
  end

  def test_sanitize_strips_ufffe_and_uffff
    assert_equal('héllo', Axlsx.sanitize("h\uFFFEé\uFFFFllo\x08"))
    assert_equal('héllo', Axlsx.sanitize(+"h\uFFFEé\uFFFFllo\x08"))
  end

  def test_sanitize_non_ascii_text_in_other_encodings
    [Encoding::ISO_8859_1, Encoding::BINARY].each do |encoding|
      assert_equal((+"caf\xE9").force_encoding(encoding), Axlsx.sanitize((+"caf\xE9\x08").force_encoding(encoding)))
    end
  end

  class InstanceValuesSubject
    def initialize(args = {})
      args.each do |key, v|
        instance_variable_set(:"@#{key}", v)
      end
    end
  end

  def test_instance_values_for
    empty = InstanceValuesSubject.new

    assert_empty(Axlsx.instance_values_for(empty), 'should generate with no ivars')

    single = InstanceValuesSubject.new(a: 2)

    assert_equal({ "a" => 2 }, Axlsx.instance_values_for(single), 'should generate for a single ivar')

    double = InstanceValuesSubject.new(a: 2, b: "c")

    assert_equal({ "a" => 2, "b" => "c" }, Axlsx.instance_values_for(double), 'should generate for multiple ivars')

    inner_obj = Object.new
    complex = InstanceValuesSubject.new(obj: inner_obj)

    assert_equal({ "obj" => inner_obj }, Axlsx.instance_values_for(complex), 'should pass value of ivar directly')

    nil_subject = InstanceValuesSubject.new(nil_obj: nil)

    assert_equal({ "nil_obj" => nil }, Axlsx.instance_values_for(nil_subject), 'should return nil ivars')
  end

  def test_hash_deep_merge
    h1 = { foo: { bar: true } }
    h2 = { foo: { baz: true } }

    assert_equal({ foo: { baz: true } }, h1.merge(h2))
    assert_equal({ foo: { bar: true, baz: true } }, Axlsx.hash_deep_merge(h1, h2))
  end

  def test_escape_formulas
    Axlsx.instance_variable_set(:@escape_formulas, nil)

    assert Axlsx.escape_formulas

    Axlsx.escape_formulas = true

    assert Axlsx.escape_formulas

    Axlsx.escape_formulas = false

    assert_false Axlsx.escape_formulas
  ensure
    Axlsx.instance_variable_set(:@escape_formulas, nil)
  end

  def test_validate_sheet_name_length
    Axlsx.instance_variable_set(:@validate_sheet_name_length, nil)

    assert Axlsx.validate_sheet_name_length

    Axlsx.validate_sheet_name_length = true

    assert Axlsx.validate_sheet_name_length

    Axlsx.validate_sheet_name_length = false

    assert_false Axlsx.validate_sheet_name_length
  ensure
    Axlsx.instance_variable_set(:@validate_sheet_name_length, nil)
  end
end
