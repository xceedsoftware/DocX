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
Xceed Words for .NET – Xceed.Words.NET.Examples – Chart Sample Application
Copyright (c) 2009-2026 - Xceed Software Inc.

This application demonstrates how to create a chart when using the API 
from the Xceed Words for .NET.

This file is part of Xceed Words for .NET. The source code in this file 
is only intended as a supplement to the documentation, and is provided 
"as is", without warranty of any kind, either expressed or implied.
*************************************************************************************/
using System.Collections.Generic;

namespace Xceed.Words.NET.Examples
{
  // Average monthly household spending by category (US$), per country.
  // The same six categories are used by every series so the Bar / Line / Radar / Area
  // charts line up and compare cleanly. "Housing" is listed first and is each country's
  // largest line item, which is why the per-point "Highest" label on point 0 is meaningful.
  internal class ChartData
  {
    public string Category
    {
      get;
      set;
    }
    public double Expenses
    {
      get;
      set;
    }

    public double Budget
    {
      get;
      set;
    }

    public static List<ChartData> CreateCanadaExpenses()
    {
      var canada = new List<ChartData>
      {
        new ChartData() { Category = "Housing", Expenses = 1480, Budget = 1550 },
        new ChartData() { Category = "Food", Expenses = 690, Budget = 720 },
        new ChartData() { Category = "Transportation", Expenses = 540, Budget = 580 },
        new ChartData() { Category = "Healthcare", Expenses = 360, Budget = 400 },
        new ChartData() { Category = "Education", Expenses = 470, Budget = 500 },
        new ChartData() { Category = "Entertainment", Expenses = 390, Budget = 430 }
      };
      return canada;
    }

    public static List<ChartData> CreateUSAExpenses()
    {
      var usa = new List<ChartData>
      {
        new ChartData() { Category = "Housing", Expenses = 1800, Budget = 1900 },
        new ChartData() { Category = "Food", Expenses = 760, Budget = 800 },
        new ChartData() { Category = "Transportation", Expenses = 590, Budget = 640 },
        new ChartData() { Category = "Healthcare", Expenses = 1120, Budget = 1200 },
        new ChartData() { Category = "Education", Expenses = 520, Budget = 560 },
        new ChartData() { Category = "Entertainment", Expenses = 410, Budget = 450 }
      };
      return usa;
    }

    public static List<ChartData> CreateBrazilExpenses()
    {
      var brazil = new List<ChartData>
      {
        new ChartData() { Category = "Housing", Expenses = 880, Budget = 950 },
        new ChartData() { Category = "Food", Expenses = 610, Budget = 660 },
        new ChartData() { Category = "Transportation", Expenses = 420, Budget = 470 },
        new ChartData() { Category = "Healthcare", Expenses = 240, Budget = 280 },
        new ChartData() { Category = "Education", Expenses = 300, Budget = 340 },
        new ChartData() { Category = "Entertainment", Expenses = 330, Budget = 360 }
      };
      return brazil;
    }
  }

  // Product-portfolio (BCG-style) bubble data. Each series is a business line; each point is a
  // product. X = market growth rate (%), Y = profit margin (%), bubble size = annual revenue (US$K).
  // The four series form recognisable clusters: Cloud = stars (high growth, high margin),
  // Enterprise = cash cows (low growth, high margin), Consumer = question marks (high growth,
  // low margin), Hardware = mature / low-margin.
  internal class BubbleData
  {
    public double XValue { get; set; }
    public double YValue { get; set; }
    public double BubbleSize { get; set; }

    public static Dictionary<string, List<BubbleData>> GenerateBubbleChartData()
    {
      return new Dictionary<string, List<BubbleData>>()
        {
            { "Cloud Services", GenerateCloudData() },
            { "Enterprise Software", GenerateEnterpriseData() },
            { "Consumer Apps", GenerateConsumerData() },
            { "Hardware", GenerateHardwareData() }
        };
    }

    private static List<BubbleData> GenerateCloudData()
    {
      return new List<BubbleData>
        {
            new BubbleData { XValue = 30, YValue = 33, BubbleSize = 5200 },
            new BubbleData { XValue = 32, YValue = 28, BubbleSize = 4200 },
            new BubbleData { XValue = 28, YValue = 31, BubbleSize = 3100 },
            new BubbleData { XValue = 35, YValue = 22, BubbleSize = 2600 },
            new BubbleData { XValue = 25, YValue = 26, BubbleSize = 1800 }
        };
    }

    private static List<BubbleData> GenerateEnterpriseData()
    {
      return new List<BubbleData>
        {
            new BubbleData { XValue = 8, YValue = 35, BubbleSize = 6000 },
            new BubbleData { XValue = 5, YValue = 40, BubbleSize = 5400 },
            new BubbleData { XValue = 6, YValue = 38, BubbleSize = 4800 },
            new BubbleData { XValue = 11, YValue = 30, BubbleSize = 3600 },
            new BubbleData { XValue = 9, YValue = 33, BubbleSize = 2900 }
        };
    }

    private static List<BubbleData> GenerateConsumerData()
    {
      return new List<BubbleData>
        {
            new BubbleData { XValue = 41, YValue = 15, BubbleSize = 1500 },
            new BubbleData { XValue = 38, YValue = 12, BubbleSize = 1200 },
            new BubbleData { XValue = 36, YValue = 11, BubbleSize = 2100 },
            new BubbleData { XValue = 33, YValue = 9, BubbleSize = 800 },
            new BubbleData { XValue = 29, YValue = 7, BubbleSize = 600 }
        };
    }

    private static List<BubbleData> GenerateHardwareData()
    {
      return new List<BubbleData>
        {
            new BubbleData { XValue = 15, YValue = 19, BubbleSize = 3800 },
            new BubbleData { XValue = 12, YValue = 16, BubbleSize = 3000 },
            new BubbleData { XValue = 7, YValue = 14, BubbleSize = 2400 },
            new BubbleData { XValue = 10, YValue = 12, BubbleSize = 1600 },
            new BubbleData { XValue = 5, YValue = 9, BubbleSize = 900 }
        };
    }
  }

  // Hierarchical revenue (US$M) by Region -> Country -> Sales channel. Leaf nodes carry the size;
  // parent rings are summed automatically by the chart, producing a clean three-ring sunburst.
  internal class SunburstData
  {
    public string Point { get; set; }
    public double? Size { get; set; }
    public List<SunburstData> Children { get; set; } = new List<SunburstData>();

    public SunburstData( string point, double? size = null )
    {
      Point = point;
      Size = size;
    }

    public static List<SunburstData> CreateSunburstData()
    {
      var sunburstData = new List<SunburstData>
        {
            new SunburstData("Americas")
            {
                Children = new List<SunburstData>
                {
                    new SunburstData("United States")
                    {
                        Children = new List<SunburstData>
                        {
                            new SunburstData("Online", 320),
                            new SunburstData("Retail", 210),
                        }
                    },
                    new SunburstData("Canada")
                    {
                        Children = new List<SunburstData>
                        {
                            new SunburstData("Online", 95),
                            new SunburstData("Retail", 70),
                        }
                    },
                    new SunburstData("Brazil", 130),
                }
            },
            new SunburstData("EMEA")
            {
                Children = new List<SunburstData>
                {
                    new SunburstData("Germany")
                    {
                        Children = new List<SunburstData>
                        {
                            new SunburstData("Online", 150),
                            new SunburstData("Retail", 120),
                        }
                    },
                    new SunburstData("United Kingdom")
                    {
                        Children = new List<SunburstData>
                        {
                            new SunburstData("Online", 135),
                            new SunburstData("Retail", 98),
                        }
                    },
                    new SunburstData("France", 110),
                }
            },
            new SunburstData("APAC")
            {
                Children = new List<SunburstData>
                {
                    new SunburstData("China")
                    {
                        Children = new List<SunburstData>
                        {
                            new SunburstData("Online", 270),
                            new SunburstData("Retail", 185),
                        }
                    },
                    new SunburstData("Japan")
                    {
                        Children = new List<SunburstData>
                        {
                            new SunburstData("Online", 125),
                            new SunburstData("Retail", 92),
                        }
                    },
                    new SunburstData("India", 145),
                }
            }
        };

      return sunburstData;
    }
  }

  // Weather observations (daily readings) grouped by climate zone. Each zone forms a distinct,
  // well-separated cloud of points, so the scatter chart clearly shows four climate "signatures"
  // in the temperature/humidity plane.
  internal class ScatterData
  {
    public double Temperature { get; set; }
    public double Humidity { get; set; }

    public static Dictionary<string, List<ScatterData>> GenerateScatterChartData()
    {
      return new Dictionary<string, List<ScatterData>>()
        {
            { "Desert Climate", GenerateDesertClimateData() },
            { "Tropical Climate", GenerateTropicalClimateData() },
            { "Temperate Climate", GenerateTemperateClimateData() },
            { "Polar Climate", GeneratePolarClimateData() }
        };
    }

    private static List<ScatterData> GenerateDesertClimateData()
    {
      return new List<ScatterData>
        {
            new ScatterData { Temperature = 40.0, Humidity = 10.2 },
            new ScatterData { Temperature = 38.5, Humidity = 9.8 },
            new ScatterData { Temperature = 42.3, Humidity = 7.4 },
            new ScatterData { Temperature = 39.1, Humidity = 11.5 },
            new ScatterData { Temperature = 41.7, Humidity = 8.2 },
            new ScatterData { Temperature = 43.0, Humidity = 6.8 },
            new ScatterData { Temperature = 37.9, Humidity = 12.0 },
            new ScatterData { Temperature = 45.5, Humidity = 5.9 },
            new ScatterData { Temperature = 40.6, Humidity = 10.0 },
            new ScatterData { Temperature = 39.8, Humidity = 9.3 }
        };
    }

    private static List<ScatterData> GenerateTropicalClimateData()
    {
      return new List<ScatterData>
        {
            new ScatterData { Temperature = 30.5, Humidity = 85.0 },
            new ScatterData { Temperature = 31.2, Humidity = 88.1 },
            new ScatterData { Temperature = 29.8, Humidity = 90.5 },
            new ScatterData { Temperature = 32.0, Humidity = 87.4 },
            new ScatterData { Temperature = 30.7, Humidity = 89.3 },
            new ScatterData { Temperature = 28.9, Humidity = 92.2 },
            new ScatterData { Temperature = 31.5, Humidity = 86.0 },
            new ScatterData { Temperature = 29.7, Humidity = 91.6 },
            new ScatterData { Temperature = 30.0, Humidity = 88.9 },
            new ScatterData { Temperature = 32.3, Humidity = 85.7 }
        };
    }

    private static List<ScatterData> GenerateTemperateClimateData()
    {
      return new List<ScatterData>
        {
            new ScatterData { Temperature = 22.0, Humidity = 60.3 },
            new ScatterData { Temperature = 19.5, Humidity = 65.0 },
            new ScatterData { Temperature = 21.3, Humidity = 63.2 },
            new ScatterData { Temperature = 18.8, Humidity = 68.1 },
            new ScatterData { Temperature = 20.4, Humidity = 62.4 },
            new ScatterData { Temperature = 23.0, Humidity = 58.6 },
            new ScatterData { Temperature = 17.9, Humidity = 70.0 },
            new ScatterData { Temperature = 24.1, Humidity = 57.2 },
            new ScatterData { Temperature = 19.7, Humidity = 64.5 },
            new ScatterData { Temperature = 21.9, Humidity = 61.8 }
        };
    }

    private static List<ScatterData> GeneratePolarClimateData()
    {
      return new List<ScatterData>
        {
            new ScatterData { Temperature = -15.2, Humidity = 40.0 },
            new ScatterData { Temperature = -20.5, Humidity = 35.5 },
            new ScatterData { Temperature = -18.3, Humidity = 42.1 },
            new ScatterData { Temperature = -22.7, Humidity = 33.4 },
            new ScatterData { Temperature = -16.0, Humidity = 38.9 },
            new ScatterData { Temperature = -19.8, Humidity = 36.2 },
            new ScatterData { Temperature = -21.4, Humidity = 34.7 },
            new ScatterData { Temperature = -17.5, Humidity = 39.0 },
            new ScatterData { Temperature = -23.1, Humidity = 32.5 },
            new ScatterData { Temperature = -14.8, Humidity = 41.3 }
        };
    }
  }

  // Six quarters of company financials (US$). Revenue rises steadily while expenses grow more
  // slowly, so the bars climb, the revenue-tendency line trends up, and Net Profit widens - a
  // clear growth story for the combo chart.
  internal class FinancialReportData
  {
    public string Category
    {
      get;
      set;
    }
    public double Revenue
    {
      get;
      set;
    }
    public double Expenses
    {
      get;
      set;
    }
    public double NetProfit
    {
      get;
      set;
    }
    public double ProfitMargin
    {
      get;
      set;
    }

    public static List<FinancialReportData> GetFinancialData()
    {
      var data = new List<FinancialReportData>
        {
            new FinancialReportData() { Category = "Q1 2024", Revenue = 480000, Expenses = 360000 },
            new FinancialReportData() { Category = "Q2 2024", Revenue = 520000, Expenses = 378000 },
            new FinancialReportData() { Category = "Q3 2024", Revenue = 565000, Expenses = 396000 },
            new FinancialReportData() { Category = "Q4 2024", Revenue = 610000, Expenses = 415000 },
            new FinancialReportData() { Category = "Q1 2025", Revenue = 648000, Expenses = 430000 },
            new FinancialReportData() { Category = "Q2 2025", Revenue = 705000, Expenses = 452000 }
        };

      // Calculate Net Profit and Profit Margin
      foreach( var item in data )
      {
        item.NetProfit = item.Revenue - item.Expenses;
        item.ProfitMargin = ( item.Revenue != 0 ) ? ( item.NetProfit / item.Revenue ) * 100 : 0;
      }

      return data;
    }
  }

  internal class Data
  {
    public string Location { get; set; }
    public double Value { get; set; }

    public Data() { }

    public Data( string location, double value )
    {
      Location = location;
      Value = value;
    }
  }

  internal class PieData
  {
    public string Category { get; set; }
    public double Expenses { get; set; }
    public double Budget { get; set; }
    public string Department { get; set; }
    public double Amount { get; set; }
    public string Company { get; set; }
    public double Percentage { get; set; }
    public string Quarter { get; set; }
    public double Sales { get; set; }

    public static List<PieData> CreateCanadaExpenses()
    {
      return new List<PieData>
        {
            new PieData() { Category = "Housing", Expenses = 1480, Budget = 1550 },
            new PieData() { Category = "Food", Expenses = 690, Budget = 720 },
            new PieData() { Category = "Transportation", Expenses = 540, Budget = 580 },
            new PieData() { Category = "Healthcare", Expenses = 360, Budget = 400 }
        };
    }

    public static List<PieData> CreateUSAExpenses()
    {
      return new List<PieData>
        {
            new PieData() { Category = "Housing", Expenses = 1800, Budget = 1900 },
            new PieData() { Category = "Food", Expenses = 760, Budget = 800 },
            new PieData() { Category = "Transportation", Expenses = 590, Budget = 640 },
            new PieData() { Category = "Healthcare", Expenses = 1120, Budget = 1200 }
        };
    }

    // Annual budget by department (US$). A few large departments dominate and a tail of smaller
    // ones rolls into the secondary plot of the bar-of-pie chart.
    public static List<PieData> CreateDepartmentExpenses()
    {
      return new List<PieData>
        {
            new PieData() { Department = "Engineering", Amount = 1250000 },
            new PieData() { Department = "Sales", Amount = 980000 },
            new PieData() { Department = "Marketing", Amount = 540000 },
            new PieData() { Department = "Operations", Amount = 420000 },
            new PieData() { Department = "Customer Support", Amount = 260000 },
            new PieData() { Department = "Human Resources", Amount = 180000 },
            new PieData() { Department = "Finance", Amount = 150000 },
            new PieData() { Department = "Legal", Amount = 90000 }
        };
    }

    // Worldwide smartphone vendor share (%, illustrative). Values sum to ~100 for a clean doughnut.
    public static List<PieData> CreateMarketShare()
    {
      return new List<PieData>
        {
            new PieData() { Company = "Samsung", Percentage = 20.1 },
            new PieData() { Company = "Apple", Percentage = 17.3 },
            new PieData() { Company = "Xiaomi", Percentage = 12.7 },
            new PieData() { Company = "Oppo", Percentage = 8.6 },
            new PieData() { Company = "Vivo", Percentage = 7.9 },
            new PieData() { Company = "Others", Percentage = 33.4 }
        };
    }

    // Annual sales (US$M). The four quarters are the headline slices; the small marketing-driven
    // extras at the tail are pulled into the secondary plot of the pie-of-pie chart.
    public static List<PieData> CreateQuarterlySales()
    {
      return new List<PieData>
        {
            new PieData() { Quarter = "Q1", Sales = 8.2 },
            new PieData() { Quarter = "Q2", Sales = 9.6 },
            new PieData() { Quarter = "Q3", Sales = 11.3 },
            new PieData() { Quarter = "Q4", Sales = 13.5 },
            new PieData() { Quarter = "Online Promo", Sales = 1.4 },
            new PieData() { Quarter = "Trade Shows", Sales = 0.9 },
            new PieData() { Quarter = "Referrals", Sales = 0.6 },
            new PieData() { Quarter = "Misc", Sales = 0.4 } // These small items appear in the secondary chart
        };
    }
  }

}
