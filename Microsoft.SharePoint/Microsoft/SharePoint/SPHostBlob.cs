using System;
using System.IO;
using Cobalt;

namespace Microsoft.SharePoint;

internal class SPHostBlob : IDisposable
{
	private long m_bsn;

	private long m_id;

	private Stream m_data;

	private Atom m_atom;

	private SPFileStreamType m_type;

	private DateTime? m_expiryUTC;

	public SPFileStreamType Type => m_type;

	public long Id
	{
		get
		{
			return m_id;
		}
		set
		{
			m_id = value;
		}
	}

	public Stream Data
	{
		get
		{
			if (m_data == null)
			{
				if (m_atom == null)
				{
					return null;
				}
				m_data = new StreamFromBytes(m_atom, 0uL);
			}
			return m_data;
		}
	}

	public Atom DataAtom
	{
		get
		{
			if (m_atom == null)
			{
				if (m_data == null)
				{
					return null;
				}
				m_atom = new DisposableAtomFromStream(m_data);
			}
			return m_atom;
		}
	}

	public long BSN
	{
		get
		{
			return m_bsn;
		}
		set
		{
			m_bsn = value;
		}
	}

	public DateTime? ExpirationUTC => m_expiryUTC;

	public SPHostBlob(long bsn, long id, Stream data, SPFileStreamType type)
		: this(bsn, id, data, type, null)
	{
	}

	public SPHostBlob(long bsn, long id, Stream data, SPFileStreamType type, DateTime? expirationUTC)
		: this(bsn, id, data, null, type, expirationUTC)
	{
	}

	public SPHostBlob(long bsn, long id, Atom atom, SPFileStreamType type, DateTime? expirationUTC)
		: this(bsn, id, null, atom, type, expirationUTC)
	{
	}

	private SPHostBlob(long bsn, long id, Stream data, Atom atom, SPFileStreamType type, DateTime? expirationUTC)
	{
		m_type = type;
		m_id = id;
		m_bsn = bsn;
		m_data = data;
		m_atom = atom;
		m_expiryUTC = expirationUTC;
	}

	public void Dispose()
	{
		if (m_data != null)
		{
			m_data.Dispose();
		}
		m_data = null;
		if (m_atom is IDisposable disposable)
		{
			disposable.Dispose();
		}
		m_atom = null;
	}
}
