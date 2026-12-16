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
using System.Collections.Generic;
using Xceed.Drawing;
using System.Xml.Linq;
using System.Globalization;
using System.Linq;
using System;

namespace Xceed.Document.NET
{
  public abstract class BaseSeries
  {


    #region Public Properties







    public virtual Color Color
    {
      get;
      set;
    }

    #endregion // Public Properties

    #region Internal Properties
    internal XElement Xml
    {
      get; private set;
    }

    // [TASK 3526] Single backing store for the series' PackagePart (previously a private field in
    // Series, ScatterSeries, SunburstSeries and BubbleSeries).
    protected PackagePart _packagePart;

    internal virtual PackagePart PackagePart
    {
      get { return _packagePart; }
      set
      {
        _packagePart = value;

        // Keep already-loaded data points in sync. LoadedDataPoints returns the backing collection
        // (or null), so this never forces a lazy load - matching the previous per-series behaviour.
        var points = this.LoadedDataPoints;
        if( points != null )
        {
          foreach( var point in points )
          {
            point.PackagePart = value;
          }
        }
      }
    }

    protected virtual IEnumerable<DataPointBase> LoadedDataPoints
    {
      get { return null; }
    }

    #endregion // Internal Properties

    #region Contructors

    internal BaseSeries( string name )
    {
    }

    internal BaseSeries( XElement xml )
    {
      this.SetXml( xml );
    }

    #endregion // Contructors

    #region Internal Method







    #endregion

    #region Protected Methods

    protected virtual void InitializeDataPoint()
    {
    }

    protected virtual void InsertDataPoint( DataPointBase dataPoint )
    {
    }

    protected void SetXml( XElement xml )
    {
      this.Xml = xml;
    }

    #endregion // Protected Methods
  }
}
