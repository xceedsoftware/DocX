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
using System.IO;

namespace Xceed.Drawing
{
  public sealed class NonClosingStream : Stream
  {
    #region Private Members

    private readonly Stream _innerStream;

    #endregion

    #region Constructors

    public NonClosingStream( Stream innerStream )
    {
      if( innerStream == null )
      {
        throw new ArgumentNullException( "innerStream" );
      }

      _innerStream = innerStream;
    }

    #endregion

    #region Properties

    public override bool CanRead
    {
      get
      {
        return _innerStream.CanRead;
      }
    }

    public override bool CanSeek
    {
      get
      {
        return _innerStream.CanSeek;
      }
    }

    public override bool CanWrite
    {
      get
      {
        return _innerStream.CanWrite;
      }
    }

    public override long Length
    {
      get
      {
        return _innerStream.Length;
      }
    }

    public override long Position
    {
      get
      {
        return _innerStream.Position;
      }
      set
      {
        _innerStream.Position = value;
      }
    }

    #endregion

    #region Public Methods

    public override void Flush()
    {
      _innerStream.Flush();
    }

    public override int Read( byte[] buffer, int offset, int count )
    {
      return _innerStream.Read( buffer, offset, count );
    }

    public override int ReadByte()
    {
      return _innerStream.ReadByte();
    }

    public override long Seek( long offset, SeekOrigin origin )
    {
      return _innerStream.Seek( offset, origin );
    }

    public override void SetLength( long value )
    {
      _innerStream.SetLength( value );
    }

    public override void Write( byte[] buffer, int offset, int count )
    {
      _innerStream.Write( buffer, offset, count );
    }

    public override void WriteByte( byte value )
    {
      _innerStream.WriteByte( value );
    }

    #endregion

    #region Protected Methods

    protected override void Dispose( bool disposing )
    {
      // The wrapped stream belongs to the caller and is deliberately left open.
    }

    #endregion
  }
}
