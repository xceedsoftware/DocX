/***************************************************************************************
 
   DocX – DocX is the community edition of Xceed Words for .NET
 
   Copyright (C) 2009-2026 Xceed Software Inc.
 
   This program is provided to you under the terms of the XCEED SOFTWARE, INC.
   COMMUNITY LICENSE AGREEMENT (for non-commercial use) as published at 
   https://github.com/xceedsoftware/DocX/blob/master/license.md
 
   For more features and fast professional support,
   pick up Xceed Words for .NET at https://xceed.com/xceed-words-for-net/
 
  *************************************************************************************/


using System.IO.Packaging;
using System.Xml.Linq;
using System.Linq;
using System.Collections.Generic;
using System;
using System.IO;

namespace Xceed.Document.NET
{
  public class LineChart : Chart
  {
    #region Private Properties



    #endregion // Private Properties

    #region Public Properties

    // [TASK 3525] Series collection is built once in BaseChart.Series; this override only
    // supplies the concrete series type for this chart. The series element name comes from
    // SeriesElementName ("ser"/c by default; "series"/cx for extension charts).
    protected override BaseSeries CreateSeries( XElement element )
    {
      return new LineSeries( element );
    }

    public Grouping Grouping
    {
      get
      {
        var chartXml = GetChartTypeXElement();

        return XElementHelpers.GetValueToEnum<Grouping>(
            chartXml.Element( XName.Get( "grouping", Document.c.NamespaceName ) ) );
      }
      set
      {
        var chartXml = GetChartTypeXElement();

        XElementHelpers.SetValueFromEnum<Grouping>(
            chartXml.Element( XName.Get( "grouping", Document.c.NamespaceName ) ), value );
      }
    }



    #endregion

    #region Protected Properties

    protected override Type AllowedSeriesType
    {
      get
      {
        return typeof( LineSeries );
      }
    }

    #endregion // Protected Properties

    #region Constructors
    [Obsolete( "LineChart() is obsolete. Use Document.AddChart<LineChart>() instead." )]
    public LineChart()
    {
    }

    #endregion

    #region Overrides

    public override void AddSeries( BaseSeries series )
    {
      // When the series has a Color set => LineChart series will color its line, not its content.
      var spPr = series.Xml.Element( XName.Get( "spPr", Document.c.NamespaceName ) );
      if( spPr != null )
      {
        if( spPr.Element( XName.Get( "ln", Document.a.NamespaceName ) ) == null )
        {
          var spPrContent = spPr.Elements().First(); // Only color tag is defined.

          var newSpPr = new XElement( XName.Get( "spPr", Document.c.NamespaceName ),
                              new XElement( XName.Get( "ln", Document.a.NamespaceName ), spPrContent ) );
          spPr.AddAfterSelf( newSpPr );
          spPr.Remove();
        }
      }

      series.PackagePart = this.PackagePart;
      base.AddSeries( series );
    }

    protected override XElement CreateExternalChartXml()
    {
      return XElement.Parse(
          @"<c:lineChart xmlns:c=""http://schemas.openxmlformats.org/drawingml/2006/chart"">
                    <c:grouping val=""standard""/>                    
                  </c:lineChart>" );
    }

    protected override XElement GetChartTypeXElement()
    {
      if( this.ExternalXml == null )
        return null;

      return this.ExternalXml.Descendants().Where( chartElement => ( chartElement.Name.LocalName == "lineChart" )
                                                                    || ( chartElement.Name.LocalName == "line3DChart" ) ).SingleOrDefault();

    }

    protected override string GetChartTypeXmlName()
    {
      if( this.ExternalXml == null )
        return null;

      var chartElement = this.ExternalXml.Descendants()
                                         .FirstOrDefault( element => ( element.Name.LocalName == "lineChart" )
                                                                  || ( element.Name.LocalName == "line3DChart" ) );

      return chartElement?.Name.LocalName;
    }

































































































































































    #endregion





  }
  public enum Grouping
  {
    [XmlName( "percentStacked" )]
    PercentStacked,
    [XmlName( "stacked" )]
    Stacked,
    [XmlName( "standard" )]
    Standard
  }


}
