using System;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class NonNullCollection<T> : Collection<T> where T : class
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="index"></param>
	/// <param name="item"></param>
	protected override void InsertItem(int index, T item)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		base.InsertItem(index, item);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="index"></param>
	/// <param name="item"></param>
	protected override void SetItem(int index, T item)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		base.SetItem(index, item);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public NonNullCollection()
	{
	}
}
