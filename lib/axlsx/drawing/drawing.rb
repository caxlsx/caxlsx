# frozen_string_literal: true

module Axlsx
  autoload :DLbls,            'axlsx/drawing/d_lbls'
  autoload :Title,            'axlsx/drawing/title'
  autoload :SeriesTitle,      'axlsx/drawing/series_title'
  autoload :Series,           'axlsx/drawing/series'
  autoload :PieSeries,        'axlsx/drawing/pie_series'
  autoload :BarSeries,        'axlsx/drawing/bar_series'
  autoload :LineSeries,       'axlsx/drawing/line_series'
  autoload :ScatterSeries,    'axlsx/drawing/scatter_series'
  autoload :BubbleSeries,     'axlsx/drawing/bubble_series'
  autoload :AreaSeries,       'axlsx/drawing/area_series'

  autoload :Scaling,          'axlsx/drawing/scaling'
  autoload :Axis,             'axlsx/drawing/axis'

  autoload :StrVal,           'axlsx/drawing/str_val'
  autoload :NumVal,           'axlsx/drawing/num_val'
  autoload :StrData,          'axlsx/drawing/str_data'
  autoload :NumData,          'axlsx/drawing/num_data'
  autoload :NumDataSource,    'axlsx/drawing/num_data_source'
  autoload :AxDataSource,     'axlsx/drawing/ax_data_source'

  autoload :SerAxis,          'axlsx/drawing/ser_axis'
  autoload :CatAxis,          'axlsx/drawing/cat_axis'
  autoload :ValAxis,          'axlsx/drawing/val_axis'
  autoload :Axes,             'axlsx/drawing/axes'

  autoload :Marker,           'axlsx/drawing/marker'

  autoload :OneCellAnchor,    'axlsx/drawing/one_cell_anchor'
  autoload :TwoCellAnchor,    'axlsx/drawing/two_cell_anchor'
  autoload :GraphicFrame,     'axlsx/drawing/graphic_frame'

  autoload :View3D,           'axlsx/drawing/view_3D'
  autoload :Chart,            'axlsx/drawing/chart'
  autoload :Pie3DChart,       'axlsx/drawing/pie_3D_chart'
  autoload :PieChart,         'axlsx/drawing/pie_chart'
  autoload :Bar3DChart,       'axlsx/drawing/doughnut_3D_chart'
  require 'axlsx/drawing/bar_3D_chart'
  require 'axlsx/drawing/doughnut_3D_chart'
  autoload :BarChart,         'axlsx/drawing/bar_chart'
  autoload :LineChart,        'axlsx/drawing/line_chart'
  autoload :Line3DChart,      'axlsx/drawing/line_3D_chart'
  autoload :ScatterChart,     'axlsx/drawing/scatter_chart'
  autoload :BubbleChart,      'axlsx/drawing/bubble_chart'
  autoload :AreaChart,        'axlsx/drawing/area_chart'

  autoload :PictureLocking,   'axlsx/drawing/picture_locking'
  autoload :Pic,              'axlsx/drawing/pic'
  autoload :Hyperlink,        'axlsx/drawing/hyperlink'

  autoload :VmlDrawing,       'axlsx/drawing/vml_drawing'
  autoload :VmlShape,         'axlsx/drawing/vml_shape'

  # A Drawing is a canvas for charts and images. Each worksheet has a single drawing that manages anchors.
  # The anchors reference the charts or images via graphical frames. This is not a trivial relationship so please do follow the advice in the note.
  # @note The recommended way to manage drawings is to use the Worksheet.add_chart and Worksheet.add_image methods.
  # @see Worksheet#add_chart
  # @see Worksheet#add_image
  # @see Chart
  # see examples/example.rb for an example of how to create a chart.
  class Drawing
    # The worksheet that owns the drawing
    # @return [Worksheet]
    attr_reader :worksheet

    # A collection of anchors for this drawing
    # only TwoCellAnchors are supported in this version
    # @return [SimpleTypedList]
    attr_reader :anchors

    # Creates a new Drawing object
    # @param [Worksheet] worksheet The worksheet that owns this drawing
    def initialize(worksheet)
      DataTypeValidator.validate "Drawing.worksheet", Worksheet, worksheet
      @worksheet = worksheet
      @worksheet.workbook.drawings << self
      @anchors = SimpleTypedList.new [TwoCellAnchor, OneCellAnchor]
    end

    # Adds an image to the chart If th end_at option is specified we create a two cell anchor. By default we use a one cell anchor.
    # @note The recommended way to manage images is to use Worksheet.add_image. Please refer to that method for documentation.
    # @see Worksheet#add_image
    # @return [Pic]
    def add_image(options = {})
      if options[:end_at]
        TwoCellAnchor.new(self, options).add_pic(options)
      else
        OneCellAnchor.new(self, options)
      end
      @anchors.last.object
    end

    # Adds a chart to the drawing.
    # @note The recommended way to manage charts is to use Worksheet.add_chart. Please refer to that method for documentation.
    # @see Worksheet#add_chart
    def add_chart(chart_type, options = {})
      TwoCellAnchor.new(self, options)
      @anchors.last.add_chart(chart_type, options)
    end

    # An array of charts that are associated with this drawing's anchors
    # @return [Array]
    def charts
      charts = @anchors.select { |a| a.object.is_a?(GraphicFrame) }
      charts.map { |a| a.object.chart }
    end

    # An array of hyperlink objects associated with this drawings images
    # @return [Array]
    def hyperlinks
      links = images.select { |a| a.hyperlink.is_a?(Hyperlink) }
      links.map(&:hyperlink)
    end

    # An array of image objects that are associated with this drawing's anchors
    # @return [Array]
    def images
      images = @anchors.select { |a| a.object.is_a?(Pic) }
      images.map(&:object)
    end

    # The index of this drawing in the owning workbooks's drawings collection.
    # @return [Integer]
    def index
      @worksheet.workbook.drawings.index(self)
    end

    # The part name for this drawing
    # @return [String]
    def pn
      format(DRAWING_PN, index + 1)
    end

    # The relational part name for this drawing
    # #NOTE This should be rewritten to return an Axlsx::Relationship object.
    # @return [String]
    def rels_pn
      format(DRAWING_RELS_PN, index + 1)
    end

    # A list of objects this drawing holds.
    # @return [Array]
    def child_objects
      charts + images + hyperlinks
    end

    # The drawing's relationships.
    # @return [Relationships]
    def relationships
      r = Relationships.new
      child_objects.each { |child| r << child.relationship }
      r
    end

    # Serializes the object
    # @param [String] str
    # @return [String]
    def to_xml_string(str = +'')
      str << '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      str << '<xdr:wsDr xmlns:xdr="' << XML_NS_XDR << '" xmlns:a="' << XML_NS_A << '">'
      anchors.each { |anchor| anchor.to_xml_string(str) }
      str << '</xdr:wsDr>'
    end
  end
end
