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
Xceed Words for .NET – Xceed.Words.NET.Examples – Sample Application
Copyright (c) 2009-2026 - Xceed Software Inc.

This application demonstrates how to use the different features when using the API 
from the Xceed Words for .NET.

This file is part of Xceed Words for .NET. The source code in this file 
is only intended as a supplement to the documentation, and is provided 
"as is", without warranty of any kind, either expressed or implied.
*************************************************************************************/
using System;
using System.Collections.Generic;
using System.Reflection;
using Xceed.Words.NET.Example;

namespace Xceed.Words.NET.Examples
{
  public class Program
  {
#if NETCORE || NET5
    internal const string SampleDirectory = @"..\..\..\Samples\";
#else
    internal const string SampleDirectory = @"..\..\Samples\";
#endif

    private static void Main( string[] args )
    {

      var version = Assembly.GetExecutingAssembly().GetName().Version;
      var versionNumber = version.Major + "." + version.Minor;
      Console.WriteLine( "\nRunning Examples of Xceed Words for .NET version " + versionNumber + ".\n" );

      //Paragraphs
      ParagraphSample.SimpleFormattedParagraphs();
      ParagraphSample.StyleParagraphs();
      ParagraphSample.ForceParagraphOnSinglePage();
      ParagraphSample.ForceMultiParagraphsOnSinglePage();
      ParagraphSample.TextActions();
      ParagraphSample.Heading();
      ParagraphSample.AddObjectsFromOtherDocument();
      ParagraphSample.MergeParagraphs();

      //Document
      DocumentSample.AddCustomProperties();
      DocumentSample.ReplaceTextWithText();
      DocumentSample.ReplaceTextWithMultipleTexts();
      DocumentSample.ReplaceTextWithObjects();
      DocumentSample.ApplyTemplate();
      DocumentSample.AppendDocument();
      DocumentSample.LoadDocumentWithFilename();
      DocumentSample.LoadDocumentWithStream();
      DocumentSample.LoadDocumentWithStringUrl();
      DocumentSample.AddHtml();
      DocumentSample.AddRtf();
      DocumentSample.AddHtmlFromFile();
      DocumentSample.AddRtfFromFile();
      DocumentSample.InsertDocument();
      DocumentSample.ReplaceTextWithHtml();
      DocumentSample.InsertParagraphsFromOtherDoc();
      DocumentSample.InsertContentsFromOtherDocument();
      DocumentSample.MergeDocumentsWithTableOfContents();
      DocumentSample.ReplaceTextAcrossParagraphs();
      DocumentSample.EnableTrackChanges();

      //Images
      ImageSample.AddPicture();
      ImageSample.AddPictureSvg();
      ImageSample.AddPictureWithTextWrapping();
      ImageSample.CopyPicture();

      // Indentation / Direction / Margins
      MarginSample.SetDirection();
      MarginSample.Indentation();
      MarginSample.Margins();

      //Header/Footers
      HeaderFooterSample.HeadersFooters();

      //Tables
      TableSample.InsertRowAndImageTable();
      TableSample.CloneTable();
      TableSample.AddTableWithTextWrapping();
      TableSample.TextDirectionTable();
      TableSample.CreateRowsFromTemplate();
      TableSample.ColumnsWidth();
      TableSample.MergeCells();
      TableSample.ShadingPattern();
      TableSample.SplitCell();
      TableSample.SplitCellInRegularTable();
      TableSample.SplitMergedCell();
      TableSample.SplitCellInMergedRows();
      TableSample.SplitCellInSimpleTable();

      //Hyperlink
      HyperlinkSample.Hyperlinks();

      //Section
      SectionSample.InsertSections();
      SectionSample.SetPageOrientations();
      SectionSample.SetTextColumnPreset();
      SectionSample.SetCustomTextColumns();

      //Lists
      ListSample.AddList();
      ListSample.AddPredefinedStyleLists();
      ListSample.AddCustomNumberedList();
      ListSample.AddCustomBulletedList();
      ListSample.AddChapterList();
      ListSample.CloneLists();
      ListSample.ModifyList();

      //Equations
      EquationSample.InsertEquation();

      //Bookmarks
      BookmarkSample.InsertBookmarks();
      BookmarkSample.ReplaceText();

      // Charts
      ChartSample.BarChart();
      ChartSample.LineChart();
      ChartSample.PieChart();
      ChartSample.Chart3D();
      ChartSample.ModifyChartData();
      ChartSample.AddChartWithTextWrapping();
      ChartSample.BubbleChart();
      ChartSample.Sunburst();
      ChartSample.ScatterChart();
      ChartSample.RadarChart();
      ChartSample.AreaChart();
      ChartSample.Combo();
      ChartSample.ModifyCombo();
      ChartSample.Surface3DCharts();
      ChartSample.PieOfPieChart();
      ChartSample.BarOfPieChart();
      ChartSample.DoughnutChart();
      ChartSample.BoxWhisker();
      ChartSample.Waterfall();
      ChartSample.BoxWhisker_CorporateCSAT();
      ChartSample.Waterfall_AnnualProfit();
      ChartSample.LineChart_StraightLines();

      //Tale of Content
      TableOfContentSample.InsertTableOfContent();
      TableOfContentSample.InsertTableOfContentWithReference();
      TableOfContentSample.UpdateTableOfContent();

      //Lines
      LineSample.InsertHorizontalLine();

      //Protection
      ProtectionSample.AddPasswordProtection();
      ProtectionSample.AddProtection();
      ProtectionSample.ChangePasswordProtection();

      //Parallel  
      ParallelSample.DoParallelActions();

      //Others
      MiscellaneousSample.CreateRecipe();
      MiscellaneousSample.CompanyReport();
      MiscellaneousSample.CreateInvoice();
      MiscellaneousSample.MailMerge();

      //PDF  
      PdfSample.ConvertToPDFWithUninstalledFont();
      PdfSample.ConvertToPDF();
      PdfSample.ConvertDocumentWithLongTablesToPDF();

      //Export to Html
      HtmlSample.ConvertToHtml();
      HtmlSample.ConvertToHtml2();
      HtmlSample.ConvertToHtml3();
      HtmlSample.ConvertList();
      HtmlSample.ConvertTables();

      //Html Insertion
      HtmlInsertionSample.AddHtmlContent();
      HtmlInsertionSample.AppendHtmlContentInline();
      HtmlInsertionSample.AppendHtmlContentWithList();
      HtmlInsertionSample.AddHtmlContentUsingHtmlStyles();
      HtmlInsertionSample.AddHtmlContentUsingDocumentDefaultStyle();
      HtmlInsertionSample.AddHtmlContentUsingReferenceParagraphStyle();
      HtmlInsertionSample.AddHtmlContentUsingDocumentDefaultStyleSource();
      HtmlInsertionSample.AddHtmlContentAtIndex();
      HtmlInsertionSample.AddHtmlFromFile();
      HtmlInsertionSample.ReplaceTextWithHtml();
      HtmlInsertionSample.AddHtmlWithMathML();

      //Txt
      TxtSample.CreateTxt();
      TxtSample.SaveToTxt();
      TxtSample.LoadToTxt();

      //Shape
      ShapeSample.AddShape();
      ShapeSample.AddShapeWithTextWrapping();
      ShapeSample.AddTextBox();
      ShapeSample.AddTextBoxWithTextWrapping();

      //Split Document
      SplitDocumentSample.SplitDocumentBySection();
      SplitDocumentSample.SplitDocumentTwoBySection();
      SplitDocumentSample.SplitDocumentThreeBySection();
      SplitDocumentSample.SplitByHeadings();
      SplitDocumentSample.SplitByHeadingsAtSpecificLevels();
      SplitDocumentSample.SplitByCustomHeadingStyle();
      SplitDocumentSample.SplitByBookmarks();
      SplitDocumentSample.SplitByBookmarkPattern();
      SplitDocumentSample.SplitByPlaceholders();
      SplitDocumentSample.SplitByPlaceholderTags();
      SplitDocumentSample.SplitByPageBreaks();
      SplitDocumentSample.SplitByPageBreakInterval();
      SplitDocumentSample.SplitByColumnBreaks();

      //CheckBox
      CheckBoxSample.ModifyCheckBox();
      CheckBoxSample.AddCheckBox();
      CheckBoxSample.InsertCheckbox();
      CheckBoxSample.ReplaceTextWithCheckbox();

      //Hyphenation
      HyphenationSample.CreateHyphenation();
      HyphenationSample.UpdateHyphenation();

      //Footnotes Endnotes
      FootnoteEndnoteSample.AddFootnotes();
      FootnoteEndnoteSample.AddCustomFootnotes();
      FootnoteEndnoteSample.AddEndnotes();

      //Digital Signature
      DigitalSignatureSample.SignWithSignatureLine();
      DigitalSignatureSample.SignWithoutSignatureLine();
      DigitalSignatureSample.VerifySignatures();
      DigitalSignatureSample.RemoveSignatures();
      DigitalSignatureSample.RemoveSignatureLines();

      //Comments
      CommentsSample.AddComments();
      CommentsSample.AddMultiParagraphComments();
      CommentsSample.ModifyComments();
      CommentsSample.DeleteComments();
      CommentsSample.AddReplies();
      CommentsSample.AddCollaborativeReviewComments();
      CommentsSample.AddReactions();
      CommentsSample.RemoveReactions();
      CommentsSample.ChangeAuthors();
      //Watermark
      WatermarkSample.AddPngPictureWatermark();
      WatermarkSample.AddJpgPictureWatermark();
      WatermarkSample.AddJpgPictureWatermarkOptions();
      WatermarkSample.AddJpgPictureWatermarkOddHeader();
      WatermarkSample.AddTextWatermark();
      WatermarkSample.AddTextWatermarkDiagonal();
      WatermarkSample.AddTextWatermarkFont();
      WatermarkSample.AddTextWatermarkColor();
      WatermarkSample.LoadPictureWatermark();
      WatermarkSample.LoadTextWatermark();
      WatermarkSample.AddMultipleSections();
      WatermarkSample.LoadAndRemoveWatermark();

      Console.WriteLine( "\nDone running Examples of Xceed Words for .NET version " + versionNumber + ".\n" );
      Console.WriteLine( "\nPress any key to exit." );
      Console.ReadKey();
    }

    #region Charts

    private class ChartData
    {
      public String Mounth
      {
        get; set;
      }
      public Double Money
      {
        get; set;
      }

      public static List<ChartData> CreateCompanyList1()
      {
        List<ChartData> company1 = new List<ChartData>();
        company1.Add( new ChartData() { Mounth = "January", Money = 100 } );
        company1.Add( new ChartData() { Mounth = "February", Money = 120 } );
        company1.Add( new ChartData() { Mounth = "March", Money = 140 } );
        return company1;
      }

      public static List<ChartData> CreateCompanyList2()
      {
        List<ChartData> company2 = new List<ChartData>();
        company2.Add( new ChartData() { Mounth = "January", Money = 80 } );
        company2.Add( new ChartData() { Mounth = "February", Money = 160 } );
        company2.Add( new ChartData() { Mounth = "March", Money = 130 } );
        return company2;
      }
    }

    #endregion
  }
}
