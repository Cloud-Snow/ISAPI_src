using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Exposes a Stream object around a SharePoint file.  </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPFileStream : Stream, IReleaseResource
{
	private Stream m_stm;

	private Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes m_ilb;

	private bool m_bReadOnly;

	private SPWeb m_web;

	internal Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes LockBytes => m_ilb;

	/// <summary>Gets a Boolean value indicating whether the current stream supports reading.</summary>
	/// <returns>true if the stream supports reading; false if the stream is closed or was opened with write-only access.</returns>
	public override bool CanRead
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_stm.CanRead;
		}
	}

	/// <summary>Gets a Boolean value indicating whether the current stream supports writing.   </summary>
	/// <returns>true if the stream supports writing; false if the stream is closed or was opened with read-only access.</returns>
	public override bool CanWrite
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (!m_bReadOnly)
			{
				return m_stm.CanWrite;
			}
			return false;
		}
	}

	/// <summary>Gets a Boolean value indicating whether the current stream supports seeking.  </summary>
	/// <returns>true if the stream supports seeking; false if the stream is closed.</returns>
	public override bool CanSeek
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_stm.CanSeek;
		}
	}

	/// <summary>Gets the length in bytes of the stream.  </summary>
	/// <returns>A long value representing the length of the stream in bytes.</returns>
	public override long Length
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_stm.Length;
		}
	}

	/// <summary>Gets or sets the current position of this stream.   </summary>
	/// <returns>The current position of this stream.</returns>
	public override long Position
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_stm.Position;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			m_stm.Position = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFileStream" /> class.</summary>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object representing the Web site that contains the file.</param>
	/// <param name="sizeHint">A 32-bit integer that specifies a buffer size.</param>
	public SPFileStream(SPWeb web, int sizeHint)
	{
		Microsoft.SharePoint.Library.IClose close = null;
		try
		{
			SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = SPCoordinatedStreamBufferFactory.CreateEmptyRaw(sizeHint);
			close = sPCoordinatedStreamBuffer as Microsoft.SharePoint.Library.IClose;
			sPCoordinatedStreamBuffer.SetFullFileFilled();
			m_ilb = sPCoordinatedStreamBuffer.GetLockBytes();
			m_stm = sPCoordinatedStreamBuffer.GetStream();
		}
		finally
		{
			close?.Close();
		}
		m_web = web;
		m_bReadOnly = false;
		m_web.PinResource(this);
	}

	internal SPFileStream(ISPCoordinatedLockBytesSource ispcsb, SPWeb web, bool readOnly)
	{
		m_stm = ispcsb.GetStream();
		m_ilb = ispcsb.GetLockBytes();
		m_stm.Position = 0L;
		m_bReadOnly = readOnly;
		m_web = web;
		m_web.PinResource(this);
	}

	internal SPFileStream(SPCoordinatedLockBytesBase clbb, SPWeb web, bool readOnly)
		: this(clbb.LockBytesSource, web, readOnly)
	{
	}

	internal SPFileStream(Stream stm, SPWeb web, bool readOnly)
	{
		m_stm = stm;
		m_ilb = SPFileStreamManager.LockBytesFromStream(m_stm);
		m_web = web;
		m_bReadOnly = readOnly;
		m_web.PinResource(this);
	}

	/// <summary>Closes the stream and releases all resources that it uses.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Close()
	{
		Release();
		m_web.UnpinResource(this);
	}

	/// <summary>Clears all buffers for this stream and causes any buffered data to be written to the underlying device.   </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Flush()
	{
		if (!CanWrite)
		{
			throw new InvalidOperationException();
		}
		m_stm.Flush();
	}

	/// <summary>Reads a block of bytes from the stream and writes the data in a given buffer.  </summary>
	/// <returns>The total number of bytes read into the buffer. This might be less than the number of bytes requested if that number of bytes is not currently available, or zero if the end of the stream is reached.</returns>
	/// <param name="buffer">When this method returns, contains the specified byte array with the values between offset and (offset + count - 1) replaced by the bytes read from the current source.</param>
	/// <param name="offset">Byte offset in array at which to begin reading.  </param>
	/// <param name="count">The maximum number of bytes to read.  </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int Read([In][Out] byte[] buffer, int offset, int count)
	{
		if (!CanRead)
		{
			throw new InvalidOperationException();
		}
		return m_stm.Read(buffer, offset, count);
	}

	/// <summary>Sets the current position of this stream to the given value.  </summary>
	/// <returns>The new position in the stream.</returns>
	/// <param name="offset">The point relative to origin from which to begin seeking.   </param>
	/// <param name="origin">Specifies the beginning, the end, or the current position as a reference point for origin, using a value of type System.IO.SeekOrigin.  </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override long Seek(long offset, SeekOrigin origin)
	{
		if (!CanSeek)
		{
			throw new InvalidOperationException();
		}
		return m_stm.Seek(offset, origin);
	}

	/// <summary>Sets the length of this stream to the given value.   </summary>
	/// <param name="value">The new length of the stream.  </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void SetLength(long value)
	{
		if (!CanWrite)
		{
			throw new InvalidOperationException();
		}
		m_stm.SetLength(value);
	}

	/// <summary>Writes a block of bytes to this stream using data from a buffer.   </summary>
	/// <param name="buffer">A byte array for the buffer containing data to write to the stream. </param>
	/// <param name="offset">The zero-based byte offset in <paramref name="buffer" /> at which to begin copying bytes to the current stream.   </param>
	/// <param name="count">The maximum number of bytes to write to the current stream. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Write(byte[] buffer, int offset, int count)
	{
		if (!CanWrite)
		{
			throw new InvalidOperationException();
		}
		m_stm.Write(buffer, offset, count);
	}

	/// <summary>Releases all resources used by the stream.  </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Release()
	{
		if (m_stm != null)
		{
			m_stm.Close();
			m_stm = null;
		}
	}
}
