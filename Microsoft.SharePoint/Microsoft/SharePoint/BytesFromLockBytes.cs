using System;
using System.IO;
using Cobalt;
using Microsoft.SharePoint.CoordinatedStreamBuffer;

namespace Microsoft.SharePoint;

internal class BytesFromLockBytes : Bytes
{
	private ILockBytes m_ilb;

	public override bool CanRead
	{
		get
		{
			m_ilb.Stat(out var pstatstg, STATFLAG.NONAME);
			return (pstatstg.grfMode & 1) == 0;
		}
	}

	public override bool CanWrite
	{
		get
		{
			m_ilb.Stat(out var _, STATFLAG.NONAME);
			return 0 == 0;
		}
	}

	public override long Length
	{
		get
		{
			m_ilb.Stat(out var pstatstg, STATFLAG.NONAME);
			return pstatstg.cbSize;
		}
	}

	public BytesFromLockBytes(ILockBytes ilb)
	{
		if (ilb == null)
		{
			throw new ArgumentException("Initializing BytesFromLockBytes with null ILockBytes.");
		}
		m_ilb = ilb;
	}

	public override void Flush()
	{
		m_ilb.Flush();
	}

	public override void SetLength(long value)
	{
		m_ilb.SetSize(value);
	}

	public unsafe override int Read(Range rangeToRead, byte[] buffer, int offset)
	{
		fixed (byte* pv = &buffer[offset])
		{
			if (m_ilb.ReadAt((long)rangeToRead.Min, pv, (uint)rangeToRead.Length, out var pcbRead) != 0)
			{
				throw new IOException("BytesFromLockBytes failed to read.");
			}
			return (int)pcbRead;
		}
	}

	public unsafe override void Write(Range rangeToWrite, byte[] buffer, int offset)
	{
		fixed (byte* pv = &buffer[offset])
		{
			if (m_ilb.WriteAt((long)rangeToWrite.Min, pv, (uint)rangeToWrite.Length, out var _) != 0)
			{
				throw new IOException("BytesFromLockBytes failed to write.");
			}
		}
	}

	public override void EnsureConnected()
	{
	}
}
