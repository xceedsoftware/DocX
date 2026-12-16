/***************************************************************************************
 
   DocX – DocX is the community edition of Xceed Words for .NET
 
   Copyright (C) 2009-2026 Xceed Software Inc.
 
   This program is provided to you under the terms of the XCEED SOFTWARE, INC.
   COMMUNITY LICENSE AGREEMENT (for non-commercial use) as published at 
   https://github.com/xceedsoftware/DocX/blob/master/license.md
 
   For more features and fast professional support,
   pick up Xceed Words for .NET at https://xceed.com/xceed-words-for-net/
 
  *************************************************************************************/


using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Reflection;

namespace Xceed.Document.NET
{
  public class Image
  {
    #region Private Members

    private string _id;
    private Document _document;

    #endregion

    #region Internal Members

    internal PackageRelationship _pr;

    #endregion

    #region Public Properties

    public string Id
    {
      get
      {
        return _id;
      }
    }

    public string FileName
    {
      get
      {
        return Path.GetFileName( _pr.TargetUri.ToString() );
      }
    }

    #endregion

    #region Constructors

    internal Image( Document document, PackageRelationship pr )
    {
      _document = document;
      _pr = pr;
      _id = pr.Id;
    }

    #endregion

    #region Public Methods

    public Stream GetStream( FileMode mode, FileAccess access )
    {
      string temp = _pr.SourceUri.OriginalString;
      string start = temp.Remove( temp.LastIndexOf( '/' ) );
      string end = _pr.TargetUri.OriginalString;
      string full = end.Contains( start ) ? end : start + "/" + end;

      return ( new PackagePartStream( _document._package.GetPart( new Uri( full, UriKind.Relative ) ).GetStream( mode, access ) ) );
    }

    public Picture CreatePicture()
    {
      return this.CreatePicture( -1f, -1f );
    }

    public Picture CreatePicture( float height, float width )
    {
      return Paragraph.CreatePicture( _document, _id, string.Empty, string.Empty, width, height );
    }

    public void Remove()
    {
      if( _document.Pictures.Any( picture => picture.Id == this.Id ) )
        return;

      // Relationship first — this is what determines document validity,
      // and it can never fail because of an open ZIP entry.
      if( _document.PackagePart != null && _document.PackagePart.RelationshipExists( _id ) )
      {
        _document.PackagePart.DeleteRelationship( _id );

      }

      if( _pr.Package != null )
      {
        var uri = PackUriHelper.ResolvePartUri( _pr.SourceUri, _pr.TargetUri );
        if( _pr.Package.PartExists( uri ) )
        {
          try
          {
            _pr.Package.DeletePart( uri );
          }
          catch( IOException )
          {
            // Entry still held open elsewhere. An orphaned media part is legal
            // OOXML — Word ignores it and drops it on next save. Better than
            // aborting the caller's operation mid-edit.
          }
        }
      }
    }
    #endregion
  }
}
