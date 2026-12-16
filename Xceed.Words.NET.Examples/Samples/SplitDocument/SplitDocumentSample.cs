/***************************************************************************************
 
   DocX – DocX is the community edition of Xceed Words for .NET
 
   Copyright (C) 2009-2026 Xceed Software Inc.
 
   This program is provided to you under the terms of the XCEED SOFTWARE, INC.
   COMMUNITY LICENSE AGREEMENT (for non-commercial use) as published at 
   https://github.com/xceedsoftware/DocX/blob/master/license.md
 
   For more features and fast professional support,
   pick up Xceed Words for .NET at https://xceed.com/xceed-words-for-net/
 
  *************************************************************************************/


/***************************************************************************************
Xceed Words for .NET – Xceed.Words.NET.Examples – Section Sample Application
Copyright (c) 2009-2026 - Xceed Software Inc.

This application demonstrates how to insert sections when using the API 
from the Xceed Words for .NET.

This file is part of Xceed Words for .NET. The source code in this file 
is only intended as a supplement to the documentation, and is provided 
"as is", without warranty of any kind, either expressed or implied.
*************************************************************************************/
using System;
using System.Collections.Generic;
using System.IO;
using Xceed.Document.NET;

namespace Xceed.Words.NET.Examples
{
  public class SplitDocumentSample
  {
    #region Private Members

    private const string SplitDocumentSampleOutputDirectory = Program.SampleDirectory + @"SplitDocument\Output\";
    private const string SplitDocumentSampleResources = Program.SampleDirectory + @"SplitDocument\Resources\";

    #endregion

    #region Constructors

    static SplitDocumentSample()
    {
      if( !Directory.Exists( SplitDocumentSample.SplitDocumentSampleOutputDirectory ) )
      {
        Directory.CreateDirectory( SplitDocumentSample.SplitDocumentSampleOutputDirectory );
      }
    }

    #endregion

    #region Public Methods - Section-based splitting

    public static void SplitDocumentBySection()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    public static void SplitDocumentTwoBySection()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    public static void SplitDocumentThreeBySection()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    #endregion

    #region Public Methods - Heading-based splitting

    public static void SplitByHeadings()
    {





      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    public static void SplitByHeadingsAtSpecificLevels()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    public static void SplitByCustomHeadingStyle()
    {





      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    #endregion

    #region Public Methods - Bookmark-based splitting

    public static void SplitByBookmarks()
    {





      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    public static void SplitByBookmarkPattern()
    {





      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    #endregion

    #region Public Methods - Placeholder (content control) splitting

    public static void SplitByPlaceholders()
    {





      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    public static void SplitByPlaceholderTags()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    #endregion

    #region Public Methods - Page-break splitting

    public static void SplitByPageBreaks()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    public static void SplitByPageBreakInterval()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    #endregion

    #region Public Methods - Column-break splitting

    public static void SplitByColumnBreaks()
    {




      // This option is available when you buy Xceed Words for .NET from https://xceed.com/xceed-words-for-net/.
    }

    #endregion

    #region Private Helpers

    private static string GetSampleOutputDirectory( string subFolderName )
    {
      var path = Path.Combine( SplitDocumentSample.SplitDocumentSampleOutputDirectory, subFolderName );
      if( !Directory.Exists( path ) )
      {
        Directory.CreateDirectory( path );
      }
      // Ensure trailing separator so callers can do outputDir + fileName.
      return path + Path.DirectorySeparatorChar;
    }

    private static string GetDocumentTitle( DocX doc, string fallback )
    {
      try
      {
        if( doc.CoreProperties != null && doc.CoreProperties.ContainsKey( "dc:title" ) )
        {
          var title = doc.CoreProperties[ "dc:title" ];
          if( !string.IsNullOrWhiteSpace( title ) )
          {
            return title;
          }
        }
      }
      catch
      {
        // Fall through to the default.
      }
      return fallback;
    }

    private static string SanitizeFileName( string name )
    {
      if( string.IsNullOrEmpty( name ) )
      {
        return "Untitled";
      }

      var invalid = Path.GetInvalidFileNameChars();
      var safe = string.Join( "_", name.Split( invalid ) ).Trim();
      return safe.Length == 0 ? "Untitled" : safe;
    }

    #endregion
  }
}
