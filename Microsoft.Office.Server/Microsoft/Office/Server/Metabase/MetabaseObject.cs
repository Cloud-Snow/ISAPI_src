using System;
using System.DirectoryServices;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;

namespace Microsoft.Office.Server.Metabase;

internal class MetabaseObject : IDisposable
{
	private DirectoryEntry m_DirectoryEntry;

	internal DirectoryEntry InternalDirectoryEntry
	{
		get
		{
			return m_DirectoryEntry;
		}
		set
		{
			m_DirectoryEntry = value;
		}
	}

	internal DirectoryEntries Children
	{
		get
		{
			if (m_DirectoryEntry == null)
			{
				throw new ObjectDisposedException(GetType().Name);
			}
			return m_DirectoryEntry.Children;
		}
	}

	public virtual MetabasePath MetabasePath
	{
		get
		{
			if (m_DirectoryEntry == null)
			{
				throw new ObjectDisposedException(GetType().Name);
			}
			return new MetabasePath(m_DirectoryEntry.Path);
		}
	}

	public virtual string Name
	{
		get
		{
			if (m_DirectoryEntry == null)
			{
				throw new ObjectDisposedException(GetType().Name);
			}
			return m_DirectoryEntry.Name;
		}
	}

	public virtual bool Exists
	{
		get
		{
			if (m_DirectoryEntry == null)
			{
				throw new ObjectDisposedException(GetType().Name);
			}
			bool result = false;
			try
			{
				result = DirectoryEntry.Exists(m_DirectoryEntry.Path);
			}
			catch (COMException ex)
			{
				if (-2147024893 != ex.ErrorCode && -2147463168 != ex.ErrorCode)
				{
					throw;
				}
			}
			return result;
		}
	}

	protected PropertyCollection Properties
	{
		get
		{
			if (m_DirectoryEntry == null)
			{
				throw new ObjectDisposedException(GetType().Name);
			}
			return m_DirectoryEntry.Properties;
		}
	}

	internal MetabaseObject()
	{
	}

	public MetabaseObject(MetabasePath path)
	{
		m_DirectoryEntry = new DirectoryEntry(path.ToString());
	}

	public virtual void Update()
	{
		if (m_DirectoryEntry == null)
		{
			throw new ObjectDisposedException(GetType().Name);
		}
		m_DirectoryEntry.CommitChanges();
	}

	protected void GetPropertyValue(string propertyName, out byte[] value)
	{
		if (m_DirectoryEntry == null)
		{
			throw new ObjectDisposedException(GetType().Name);
		}
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		value = null;
		PropertyValueCollection propertyValueCollection = m_DirectoryEntry.Properties[propertyName];
		if (propertyValueCollection == null || !(propertyValueCollection.Value is object[] array))
		{
			return;
		}
		value = new byte[array.Length];
		for (int i = 0; i < array.Length; i = checked(i + 1))
		{
			if (!byte.TryParse(array[i] as string, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out value[i]))
			{
				throw new InvalidOperationException();
			}
		}
	}

	protected void SetPropertyValue(string propertyName, byte[] value)
	{
		if (m_DirectoryEntry == null)
		{
			throw new ObjectDisposedException(GetType().Name);
		}
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		if (value == null)
		{
			m_DirectoryEntry.Properties[propertyName]?.Clear();
			return;
		}
		m_DirectoryEntry.Invoke("Put", propertyName, value);
	}

	protected bool IsPropertyInherited(string propertyName)
	{
		if (m_DirectoryEntry == null)
		{
			throw new ObjectDisposedException(GetType().Name);
		}
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		object obj = m_DirectoryEntry.Invoke("GetPropertyAttribObj", propertyName);
		if (obj == null)
		{
			return false;
		}
		Type type = obj.GetType();
		return (bool)type.InvokeMember("IsInherit", BindingFlags.GetProperty, null, obj, null, CultureInfo.InvariantCulture);
	}

	protected virtual void Invoke(string methodName, params object[] args)
	{
		if (m_DirectoryEntry == null)
		{
			throw new ObjectDisposedException(GetType().Name);
		}
		if (args == null)
		{
			m_DirectoryEntry.Invoke(methodName);
		}
		else
		{
			m_DirectoryEntry.Invoke(methodName, args);
		}
	}

	public virtual void Dispose()
	{
		if (m_DirectoryEntry != null)
		{
			m_DirectoryEntry.Dispose();
			m_DirectoryEntry = null;
		}
	}
}
