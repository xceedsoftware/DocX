/***************************************************************************************
 
   DocX – DocX is the community edition of Xceed Words for .NET
 
   Copyright (C) 2009-2026 Xceed Software Inc.
 
   This program is provided to you under the terms of the XCEED SOFTWARE, INC.
   COMMUNITY LICENSE AGREEMENT (for non-commercial use) as published at 
   https://github.com/xceedsoftware/DocX/blob/master/license.md
 
   For more features and fast professional support,
   pick up Xceed Words for .NET at https://xceed.com/xceed-words-for-net/
 
  *************************************************************************************/


using System.Xml.Linq;

namespace Xceed.Document.NET
{
  public class LineSeries : Series
  {

    #region Constructors
    public LineSeries( string name ) : base( name )
    {
    }

    internal LineSeries( XElement xml ) : base( xml )
    {
    }

    #endregion // Constructors

    #region Public Properties

    public bool Smooth
    {
      get
      {
        var smooth = this.Xml.Element( XName.Get( "smooth", Document.c.NamespaceName ) );
        if( smooth == null )
          return true;

        var val = smooth.Attribute( XName.Get( "val" ) );
        if( val == null )
          return true;

        // String compare without a System.StringComparison reference, since this series file
        // only imports System.Xml.Linq; covers the "1"/"true"/"True" CT_Boolean forms.
        return ( val.Value == "1" ) || ( val.Value.ToLowerInvariant() == "true" );
      }
      set
      {
        var smooth = this.Xml.Element( XName.Get( "smooth", Document.c.NamespaceName ) );
        if( smooth == null )
        {
          smooth = new XElement( XName.Get( "smooth", Document.c.NamespaceName ) );

          // Per CT_LineSer, <c:smooth> follows <c:val>; place it there when possible so strict
          // consumers do not prompt to repair. Word also tolerates a trailing position.
          var valElement = this.Xml.Element( XName.Get( "val", Document.c.NamespaceName ) );
          if( valElement != null )
            valElement.AddAfterSelf( smooth );
          else
            this.Xml.Add( smooth );
        }

        smooth.SetAttributeValue( XName.Get( "val" ), value ? "1" : "0" );
      }
    }

    #endregion // Public Properties

    #region Overrides

    protected override XElement GetSpPrElement( XElement colorData, string widthValue = null )
    {
      if( string.IsNullOrEmpty( widthValue ) )
      {
        return new XElement( XName.Get( "spPr", Document.c.NamespaceName ),
            new XElement( XName.Get( "ln", Document.a.NamespaceName ), colorData ) );
      }
      else
      {
        return base.GetSpPrElement( colorData, widthValue );
      }
    }

    #endregion // Overrides
  }
}
