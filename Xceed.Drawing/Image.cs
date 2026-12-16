/***************************************************************************************
 
   DocX – DocX is the community edition of Xceed Words for .NET
 
   Copyright (C) 2009-2026 Xceed Software Inc.
 
   This program is provided to you under the terms of the XCEED SOFTWARE, INC.
   COMMUNITY LICENSE AGREEMENT (for non-commercial use) as published at 
   https://github.com/xceedsoftware/DocX/blob/master/license.md
 
   For more features and fast professional support,
   pick up Xceed Words for .NET at https://xceed.com/xceed-words-for-net/
 
  *************************************************************************************/


#if NET5
using SkiaSharp;
using System;

#else
using System;
using System.Drawing;
#endif

using System.IO;

namespace Xceed.Drawing
{
  public class Image : System.IDisposable
  {
    #region Private Members

#if NET5
    private SKImage m_image;
#else
    private System.Drawing.Image m_image;
#endif

    #endregion

    #region Constructors

    private Image(
#if NET5
            SKImage image
#else
            System.Drawing.Image image
#endif
      )
    {
      m_image = image;
    }

    #endregion

    #region Properties

    #region Height

    public int Height
    {
      get
      {
        return m_image.Height;
      }
    }

    #endregion

    #region HorizontalResolution

    public float HorizontalResolution
    {
      get
      {
#if NET5
        return -1f;
#else
        return m_image.HorizontalResolution;
#endif
      }
    }

    #endregion

    #region Value

#if NET5
    public SKImage Value
#else
    public System.Drawing.Image Value
#endif
    {
      get
      {
        return m_image;
      }
    }

    #endregion

    #region VerticalResolution

    public float VerticalResolution
    {
      get
      {
#if NET5
        return -1f;
#else
        return m_image.VerticalResolution;
#endif
      }
    }

    #endregion

    #region Width

    public int Width
    {
      get
      {
        return m_image.Width;
      }
    }

    #endregion

    #region Format

    public string Format
    {
      get
      {
        return this.DetectFormat();
      }
    }

    #endregion

    #endregion

    #region Static Methods

    public static Image FromBitmap( Bitmap bitmap )
    {
#if NET5
      return new Image( SKImage.FromBitmap( bitmap.Value ) );
#else
      return new Image( bitmap.Value );
#endif
    }

    public static Image FromStream( Stream stream )
    {
#if NET5
      stream.Position = 0;
      var skImage = SKImage.FromEncodedData( stream );
      return ( skImage != null ) ? new Image( skImage ) : null;
#else
      var systemImage = System.Drawing.Image.FromStream( stream );

      if( systemImage is System.Drawing.Imaging.Metafile )
      {
        systemImage = Image.RasterizeMetafile( systemImage );
      }

      return new Image( systemImage );
#endif
    }

#if !NET5
    private static System.Drawing.Image RasterizeMetafile( System.Drawing.Image metafile )
    {
      var scale = 1f;
      var largestSide = Math.Max( metafile.Width, metafile.Height );
      if( ( largestSide > 0 ) && ( largestSide < 1200 ) )
      {
        scale = 1200f / largestSide;
      }

      var width = Math.Max( 1, (int)( metafile.Width * scale ) );
      var height = Math.Max( 1, (int)( metafile.Height * scale ) );

      using( var bitmap = new System.Drawing.Bitmap( width, height, System.Drawing.Imaging.PixelFormat.Format32bppArgb ) )
      {
        bitmap.SetResolution( metafile.HorizontalResolution * scale, metafile.VerticalResolution * scale );

        using( var graphics = System.Drawing.Graphics.FromImage( bitmap ) )
        {
          graphics.Clear( System.Drawing.Color.Transparent );
          graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
          graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
          graphics.DrawImage( metafile, 0, 0, width, height );
        }

        metafile.Dispose();

        // The stream must stay alive as long as the image exists (GDI+ requirement),
        // so it is intentionally not disposed here.
        var pngStream = new System.IO.MemoryStream();
        bitmap.Save( pngStream, System.Drawing.Imaging.ImageFormat.Png );
        pngStream.Position = 0;

        return System.Drawing.Image.FromStream( pngStream );
      }
    }
#endif

    public static Image FromFile( string file )
    {
#if NET5
      return new Image( SKImage.FromEncodedData( file ) );
#else
      return new Image( System.Drawing.Image.FromFile( file ) );
#endif
    }

    public static string DetectFormat( Stream stream )
    {
      if( stream == null )
      {
        throw new ArgumentNullException( "stream" );
      }
      if( !stream.CanRead || !stream.CanSeek )
      {
        throw new ArgumentException( "The stream must be readable and seekable.", "stream" );
      }
      // Detection only inspects the content, so the caller gets its stream back open and where it was.
      var startPosition = stream.Position;
      try
      {
        stream.Position = 0;
#if NET5
        // SKCodec.Create takes ownership of the stream it is given, so it gets a wrapper it may close.
        using( var codec = SKCodec.Create( new Xceed.Drawing.NonClosingStream( stream ) ) )
        {
          return ( codec != null ) ? codec.EncodedFormat.ToString() : null;
        }
#else
        using( var image = Image.FromStream( stream ) )
        {
          return image.DetectFormat();
        }
#endif
      }
      finally
      {
        stream.Position = startPosition;
      }
    }

    public static Image Clone( Image image )
    {
      if( image == null )
        return null;

#if NET5
      // Get the width and height of the original image
      int width = image.Width;
      int height = image.Height;

      // Create a new surface with the same dimensions
      using( var surface = SKSurface.Create( new SKImageInfo( width, height ) ) )
      {
        // Get the canvas from the new surface
        var canvas = surface.Canvas;

        // Clear the canvas (optional)
        canvas.Clear( SKColors.Transparent );

        // Draw the original image onto the canvas
        canvas.DrawImage( image.Value, 0, 0 );

        // Retrieve the drawn content as a new SKImage
        return new Image( surface.Snapshot() );
      }
      // or
      //var imageSize = image.Value.Info.Size;
      //var clonedBitmap = new SKBitmap( imageSize.Width, imageSize.Height, image.Value.ColorType, image.Value.AlphaType );
      //using( var canvas = new SKCanvas( clonedBitmap ) )
      //{
      //  canvas.Clear( SKColors.Transparent );
      //  canvas.DrawImage( image.Value, SKRect.Create( imageSize ) );
      //}
      //image = new Image( SKImage.FromBitmap( clonedBitmap ) );
#else
      return new Image( image.Value.Clone() as System.Drawing.Image );
#endif
    }

    public static Image ComposeSignatureLine( Image signatureLinePlaceholder, Image signature, string signerText )
    {
      if( signature == null )
      {
        return signatureLinePlaceholder;
      }

      if( signatureLinePlaceholder == null )
      {
        return signature;
      }

#if NET5
      return signature;
#else
      try
      {
        var canvasWidth = Math.Max( signatureLinePlaceholder.Width, 900 );
        var canvasHeight = Math.Max( signatureLinePlaceholder.Height, (int)( canvasWidth * ( (float)signatureLinePlaceholder.Height / Math.Max( 1, signatureLinePlaceholder.Width ) ) ) );

        using( var bitmap = new System.Drawing.Bitmap( canvasWidth, canvasHeight, System.Drawing.Imaging.PixelFormat.Format32bppArgb ) )
        {
          using( var graphics = System.Drawing.Graphics.FromImage( bitmap ) )
          {
            graphics.Clear( System.Drawing.Color.Transparent );
            graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            graphics.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
            graphics.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;

            // Background: the signature line placeholder ("X" and its line).
            graphics.DrawImage( signatureLinePlaceholder.Value, 0, 0, canvasWidth, canvasHeight );

            var lineY = canvasHeight * 0.52f;
            var signatureMaxWidth = canvasWidth * 0.74f;
            var signatureMaxHeight = lineY * 0.88f;

            // Keep the aspect ratio of the signature.
            var signatureRatio = (float)signature.Width / Math.Max( 1, signature.Height );
            var signatureHeight = signatureMaxHeight;
            var signatureWidth = signatureHeight * signatureRatio;
            if( signatureWidth > signatureMaxWidth )
            {
              signatureWidth = signatureMaxWidth;
              signatureHeight = signatureWidth / signatureRatio;
            }

            // Placed after the "X", sitting on the line.
            var signatureX = canvasWidth * 0.14f;
            var signatureY = lineY - signatureHeight;
            graphics.DrawImage( signature.Value, signatureX, signatureY, signatureWidth, signatureHeight );

            // The signer name, under the line.
            if( !string.IsNullOrEmpty( signerText ) )
            {
              var fontSize = Math.Max( 6f, canvasHeight * 0.085f );
              using( var font = new System.Drawing.Font( "Arial", fontSize, System.Drawing.GraphicsUnit.Pixel ) )
              using( var brush = new System.Drawing.SolidBrush( System.Drawing.Color.Black ) )
              {
                graphics.DrawString( signerText, font, brush, canvasWidth * 0.14f, lineY + ( canvasHeight * 0.16f ) );
              }
            }
          }

          // The stream must stay alive as long as the image exists (GDI+ requirement).
          var pngStream = new System.IO.MemoryStream();
          bitmap.Save( pngStream, System.Drawing.Imaging.ImageFormat.Png );
          pngStream.Position = 0;

          return new Image( System.Drawing.Image.FromStream( pngStream ) );
        }
      }
      catch( Exception )
      {
        return signature;
      }
#endif
    }

    public static MemoryStream CompressJPEG( Image image, int quality )
    {
      if( image == null )
        return null;

#if NET5
      var memoryStream = new MemoryStream();
      var data = image.Value.Encode( SKEncodedImageFormat.Jpeg, quality );
      data.SaveTo( memoryStream );

      return memoryStream;
#else
      System.Drawing.Imaging.ImageCodecInfo imageCodecInfo;
      System.Drawing.Imaging.Encoder encoder;
      System.Drawing.Imaging.EncoderParameter encoderParameter;
      System.Drawing.Imaging.EncoderParameters encoderParameters;

      imageCodecInfo = Image.GetEncoderInfo( "image/jpeg" );
      encoder = System.Drawing.Imaging.Encoder.Quality;
      encoderParameters = new System.Drawing.Imaging.EncoderParameters( 1 );
      encoderParameter = new System.Drawing.Imaging.EncoderParameter( encoder, (long)quality );
      encoderParameters.Param[ 0 ] = encoderParameter;

      var memoryStream = new System.IO.MemoryStream();
      image.Value.Save( memoryStream, imageCodecInfo, encoderParameters );
      memoryStream.Flush();

      return memoryStream;
#endif
    }

#if !NET5
    private static System.Drawing.Imaging.ImageCodecInfo GetEncoderInfo( string mimeType )
    {
      int i;
      System.Drawing.Imaging.ImageCodecInfo[] encoders;
      encoders = System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders();

      for( i = 0; i < encoders.Length; ++i )
      {
        if( encoders[ i ].MimeType == mimeType ) return encoders[ i ];
      }

      return null;
    }
#endif

    #endregion

    #region Public Methods

    public Image Draw( uint rotation, RectangleF cropping, out float updatedWidthPercent, out float updatedHeightPercent )
    {
      updatedWidthPercent = 1f;
      updatedHeightPercent = 1f;

      var rotatedImage = new Bitmap( m_image.Width, m_image.Height );
#if NET5
      using( var canvas = new SKCanvas( rotatedImage.Value ) )
      {
        canvas.Clear( SKColors.White );

        canvas.Translate( rotatedImage.Value.Width / 2, rotatedImage.Value.Height / 2 ); // set the rotation point as the center into the matrix
        canvas.RotateDegrees( rotation ); // rotate
        canvas.Translate( -rotatedImage.Value.Width / 2, -rotatedImage.Value.Height / 2 ); // restore rotation point into the matrix

        var scaleX = (float)rotatedImage.Value.Width / m_image.Width;
        var scaleY = (float)rotatedImage.Value.Height / m_image.Height;

        if( cropping != RectangleF.Empty )
        {
          var cropLeft = (int)( cropping.X / 100f * m_image.Width );
          var cropTop = (int)( cropping.Y / 100f * m_image.Height );
          var cropWidth = (int)( m_image.Width - ( cropping.Width / 100f * m_image.Width ) - cropLeft );
          var cropHeight = (int)( m_image.Height - ( cropping.Height / 100f * m_image.Height ) - cropTop );

          var srcRect = SKRectI.Create( cropLeft, cropTop, cropWidth, cropHeight );
          var destRect = SKRect.Create( 0, 0, rotatedImage.Value.Width, rotatedImage.Value.Height );

          canvas.DrawImage( m_image, srcRect, destRect );
        }
        else
        {
          canvas.DrawImage( m_image, SKRect.Create( 0, 0, m_image.Width * scaleX, m_image.Height * scaleY ) ); // draw the image on the new bitmap
        }
      }
#else
      using( var g = System.Drawing.Graphics.FromImage( rotatedImage.Value ) )
      {
        g.Clear( Color.White.Value );  // Use the Background color of the paper to draw transparency.

        g.TranslateTransform( m_image.Width / 2, m_image.Height / 2 ); //set the rotation point as the center into the matrix
        g.RotateTransform( rotation ); //rotate
        g.TranslateTransform( g.VisibleClipBounds.X, g.VisibleClipBounds.Y ); //restore rotation point into the matrix

        updatedWidthPercent = g.VisibleClipBounds.Width / m_image.Width;
        updatedHeightPercent = g.VisibleClipBounds.Height / m_image.Height;

        g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.High;
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
        g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;

        if( cropping != RectangleF.Empty )
        {
          var cropLeft = System.Convert.ToInt32( cropping.X / 100f * m_image.Width );
          var cropTop = System.Convert.ToInt32( cropping.Y / 100f * m_image.Height );
          var cropWidth = System.Convert.ToInt32( m_image.Width - ( cropping.Width / 100f * m_image.Width ) - cropLeft );
          var cropHeight = System.Convert.ToInt32( m_image.Height - ( cropping.Height / 100f * m_image.Height ) - cropTop );
          g.DrawImage( m_image,
                       new Rectangle( 0, 0, m_image.Width, m_image.Height ),
                       new Rectangle( cropLeft, cropTop, cropWidth, cropHeight ),
                       System.Drawing.GraphicsUnit.Pixel );
        }
        else
        {
          g.DrawImage( m_image, 0f, 0f, m_image.Width * updatedWidthPercent, m_image.Height * updatedHeightPercent ); //draw the image on the new bitmap
        }
      }
#endif

      return Image.FromBitmap( rotatedImage );
    }

    public void Dispose()
    {
      m_image.Dispose();
    }

    #endregion

    #region Private Methods

    private string DetectFormat()
    {
      var image = this.Value;

#if NET5
      if( image.Encode( SKEncodedImageFormat.Jpeg, 100 ) != null )
        return "JPEG";
      else if( image.Encode( SKEncodedImageFormat.Png, 100 ) != null )
        return "PNG";
      else if( image.Encode( SKEncodedImageFormat.Gif, 100 ) != null )
        return "GIF";
      else if( image.Encode( SKEncodedImageFormat.Bmp, 100 ) != null )
        return "BMP";
      else
        throw new Exception( "Picture has an invalid format." );
#else
      if( System.Drawing.Imaging.ImageFormat.Jpeg.Equals( image.RawFormat ) )
        return "JPEG";
      else if( System.Drawing.Imaging.ImageFormat.Png.Equals( image.RawFormat ) )
        return "PNG";
      else if( System.Drawing.Imaging.ImageFormat.Gif.Equals( image.RawFormat ) )
        return "GIF";
      else if( System.Drawing.Imaging.ImageFormat.Tiff.Equals( image.RawFormat ) )
        return "TIFF";
      else if( System.Drawing.Imaging.ImageFormat.Bmp.Equals( image.RawFormat ) )
        return "BMP";
      else
        throw new Exception( "Picture has an invalid format." );
#endif
    }

    #endregion
  }
}
