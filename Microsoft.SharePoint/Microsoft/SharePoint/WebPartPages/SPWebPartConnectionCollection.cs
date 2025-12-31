using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>A collection of <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebPartConnection" />objects.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public sealed class SPWebPartConnectionCollection : CollectionBase
{
	private bool _readOnly;

	private string _readOnlyExceptionMessageKey;

	private SPWebPartManager _manager;

	/// <summary>Gets a value that indicates whether the collection is read-only </summary>
	public bool IsReadOnly
	{
		get
		{
			return _readOnly;
		}
		internal set
		{
			_readOnly = value;
		}
	}

	/// <param name="index"></param>
	public SPWebPartConnection this[int index]
	{
		get
		{
			return (SPWebPartConnection)base.List[index];
		}
		set
		{
			base.List[index] = value;
		}
	}

	/// <param name="id"></param>
	public SPWebPartConnection this[string id]
	{
		get
		{
			foreach (SPWebPartConnection item in base.List)
			{
				if (string.Equals(item.ID, id, StringComparison.InvariantCultureIgnoreCase))
				{
					return item;
				}
			}
			return null;
		}
	}

	public SPWebPartConnectionCollection()
	{
	}

	internal SPWebPartConnectionCollection(SPWebPartManager spwpm)
	{
		_manager = spwpm;
	}

	/// <param name="value"></param>
	public int Add(SPWebPartConnection value)
	{
		return base.List.Add(value);
	}

	private void CheckReadOnly()
	{
		if (_readOnly)
		{
			throw new InvalidOperationException(WebPartPageResource.GetString("SPWebPartManager_SPWebPartConnectionsReadOnly", _readOnlyExceptionMessageKey));
		}
	}

	/// <param name="value"></param>
	public bool Contains(SPWebPartConnection value)
	{
		return base.List.Contains(value);
	}

	internal bool ContainsProvider(System.Web.UI.WebControls.WebParts.WebPart provider)
	{
		foreach (SPWebPartConnection item in base.List)
		{
			if (item.Provider == provider)
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Copies the elements of <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebPartConnectionCollection" /> to an array, starting at a particular array index.</summary>
	/// <param name="array"></param>
	/// <param name="index"></param>
	public void CopyTo(SPWebPartConnection[] array, int index)
	{
		base.List.CopyTo(array, index);
	}

	/// <param name="value"></param>
	public int IndexOf(SPWebPartConnection value)
	{
		return base.List.IndexOf(value);
	}

	/// <param name="index"></param>
	/// <param name="value"></param>
	public void Insert(int index, SPWebPartConnection value)
	{
		base.List.Insert(index, value);
	}

	protected override void OnClear()
	{
		CheckReadOnly();
		base.OnClear();
	}

	protected override void OnInsert(int index, object value)
	{
		CheckReadOnly();
		((SPWebPartConnection)value).SetWebPartManager(_manager);
		base.OnInsert(index, value);
	}

	protected override void OnRemove(int index, object value)
	{
		CheckReadOnly();
		base.OnRemove(index, value);
	}

	protected override void OnSet(int index, object oldValue, object newValue)
	{
		CheckReadOnly();
		((SPWebPartConnection)oldValue).SetWebPartManager(null);
		((SPWebPartConnection)newValue).SetWebPartManager(_manager);
		base.OnSet(index, oldValue, newValue);
	}

	protected override void OnValidate(object value)
	{
		base.OnValidate(value);
		if (value == null)
		{
			throw new ArgumentNullException("value", WebPartPageResource.GetString("Collection_CantAddNull"));
		}
		if (!(value is SPWebPartConnection))
		{
			throw new ArgumentException(WebPartPageResource.GetString("Collection_InvalidType", "SPWebPartConnection"), "value");
		}
	}

	/// <param name="value"></param>
	public void Remove(SPWebPartConnection value)
	{
		base.List.Remove(value);
	}

	internal void SetReadOnlyExceptionKey(string exceptionMessageKey)
	{
		_readOnlyExceptionMessageKey = exceptionMessageKey;
		_readOnly = true;
	}

	internal void SetWebPartManager(SPWebPartManager manager)
	{
		_manager = manager;
		IEnumerator enumerator = GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				SPWebPartConnection value = (SPWebPartConnection)enumerator.Current;
				_manager.SPWebPartConnections.Add(value);
			}
		}
		finally
		{
			IDisposable disposable = enumerator as IDisposable;
			if (disposable != null)
			{
				disposable.Dispose();
			}
		}
	}
}
