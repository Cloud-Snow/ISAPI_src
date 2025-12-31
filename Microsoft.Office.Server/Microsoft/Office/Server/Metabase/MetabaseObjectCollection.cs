using System;
using System.Collections;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.IO;

namespace Microsoft.Office.Server.Metabase;

internal class MetabaseObjectCollection<T> : IEnumerable<T>, IEnumerable where T : MetabaseObject, new()
{
	private MetabasePath m_ContainerPath;

	private string m_SchemaClassName;

	public virtual T this[string name]
	{
		get
		{
			DirectoryEntry directoryEntry = Find(name);
			if (directoryEntry == null)
			{
				return null;
			}
			return new T
			{
				InternalDirectoryEntry = directoryEntry
			};
		}
	}

	internal MetabaseObjectCollection(MetabasePath containerPath, string schemaClassName)
	{
		if (containerPath == null)
		{
			throw new ArgumentNullException("containerPath");
		}
		m_ContainerPath = containerPath;
		m_SchemaClassName = schemaClassName;
	}

	public virtual T Add(string name)
	{
		DirectoryEntry internalDirectoryEntry;
		using (MetabaseObject metabaseObject = new MetabaseObject(m_ContainerPath))
		{
			internalDirectoryEntry = metabaseObject.Children.Add(name, m_SchemaClassName);
		}
		T result = null;
		try
		{
			result = new T
			{
				InternalDirectoryEntry = internalDirectoryEntry
			};
			result.Update();
			return result;
		}
		catch
		{
			result?.Dispose();
			throw;
		}
	}

	public virtual void Remove(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		MetabaseObject metabaseObject = null;
		DirectoryEntry directoryEntry = null;
		try
		{
			metabaseObject = new MetabaseObject(m_ContainerPath);
			directoryEntry = metabaseObject.Children.Find(name, m_SchemaClassName);
			if (directoryEntry != null)
			{
				metabaseObject.Children.Remove(directoryEntry);
			}
		}
		finally
		{
			metabaseObject?.Dispose();
			directoryEntry?.Dispose();
		}
	}

	public virtual bool Contains(string name)
	{
		bool flag = false;
		DirectoryEntry directoryEntry = null;
		try
		{
			directoryEntry = Find(name);
			return null != directoryEntry;
		}
		finally
		{
			directoryEntry?.Dispose();
		}
	}

	private DirectoryEntry Find(string name)
	{
		MetabaseObject metabaseObject = null;
		DirectoryEntry result = null;
		try
		{
			metabaseObject = new MetabaseObject(m_ContainerPath);
			result = metabaseObject.Children.Find(name, m_SchemaClassName);
		}
		catch (DirectoryNotFoundException)
		{
		}
		finally
		{
			metabaseObject?.Dispose();
		}
		return result;
	}

	public virtual IEnumerator<T> GetEnumerator()
	{
		using MetabaseObject container = new MetabaseObject(m_ContainerPath);
		foreach (DirectoryEntry entry in container.Children)
		{
			if (m_SchemaClassName == null || m_SchemaClassName.Length == 0 || string.Compare(entry.SchemaClassName, m_SchemaClassName, ignoreCase: true, CultureInfo.InvariantCulture) == 0)
			{
				yield return new T
				{
					InternalDirectoryEntry = entry
				};
			}
			else
			{
				entry.Dispose();
			}
		}
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return ((IEnumerable<T>)this).GetEnumerator();
	}
}
