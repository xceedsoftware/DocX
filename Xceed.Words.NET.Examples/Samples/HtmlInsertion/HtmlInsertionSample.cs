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
Xceed Words for .NET – Xceed.Words.NET.Examples – Html Sample Application
Copyright (c) 2009-2026 - Xceed Software Inc.

This application demonstrates how to insert, append and replace HTML content in a
document when using the API from the Xceed Words for .NET.

This file is part of Xceed Words for .NET. The source code in this file 
is only intended as a supplement to the documentation, and is provided 
"as is", without warranty of any kind, either expressed or implied.
*************************************************************************************/

using System;
using System.IO;
using Xceed.Document.NET;
using Xceed.Drawing;

namespace Xceed.Words.NET.Examples
{
  public class HtmlInsertionSample
  {
    #region Private Members

    private const string HtmlInsertionSampleResourcesDirectory = Program.SampleDirectory + @"HtmlInsertion\Resources\";
    private const string HtmlInsertionSampleOutputDirectory = Program.SampleDirectory + @"HtmlInsertion\Output\";

    #endregion

    #region Constructors

    static HtmlInsertionSample()
    {
      // Make sure the Output directory exists so the samples can save into it.
      if( !Directory.Exists( HtmlInsertionSample.HtmlInsertionSampleOutputDirectory ) )
      {
        Directory.CreateDirectory( HtmlInsertionSample.HtmlInsertionSampleOutputDirectory );
      }
    }

    #endregion

    #region Public Methods

    public static void AddHtmlContent()
    {




      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AppendHtmlContentInline()
    {





      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AppendHtmlContentWithList()
    {




      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AddHtmlContentUsingHtmlStyles()
    {



      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AddHtmlContentUsingDocumentDefaultStyle()
    {





      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AddHtmlContentUsingReferenceParagraphStyle()
    {




      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AddHtmlContentUsingDocumentDefaultStyleSource()
    {







      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AddHtmlContentAtIndex()
    {





      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AddHtmlFromFile()
    {





      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void ReplaceTextWithHtml()
    {





      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    public static void AddHtmlWithMathML()
    {




      // This option is available when you buy Xceed Words for .NET from
      // https://xceed.com/xceed-words-for-net/.
    }

    #endregion

    #region Private Methods

    private static string BuildSampleHtml()
    {
      return "<!DOCTYPE html>" +
              "<html lang='en'>" +
                "<head>" +
                  "<meta charset='UTF-8'>" +
                  "<title>HTML Sample</title>" +
                  "<style>" +
                    "h2 { color: #2c3e50; }" +
                    "table { border-collapse: collapse; width: 100%; }" +
                    "td, th { border: 1px solid #bbbbbb; text-align: left; padding: 6px; }" +
                    "th { background-color: #e0e0e0; }" +
                  "</style>" +
                "</head>" +
                "<body>" +
                  "<h2>HTML Sample Content</h2>" +
                  "<p>This paragraph mixes <b>bold</b>, <i>italic</i>, <u>underlined</u> " +
                  "and <span style='color:#c0392b;'>colored</span> text.</p>" +
                  "<h3>An ordered list</h3>" +
                  "<ol>" +
                    "<li>First</li>" +
                    "<li>Second" +
                      "<ul>" +
                        "<li>Second-a</li>" +
                        "<li>Second-b</li>" +
                      "</ul>" +
                    "</li>" +
                    "<li>Third</li>" +
                  "</ol>" +
                  "<h3>A small table</h3>" +
                  "<table>" +
                    "<tr><th>Product</th><th>Price</th></tr>" +
                    "<tr><td>Widget</td><td>$9.99</td></tr>" +
                    "<tr><td>Gadget</td><td>$14.50</td></tr>" +
                  "</table>" +
                "</body>" +
              "</html>";
    }

    #endregion
  }
}
