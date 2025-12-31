using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>A read-only collection of the ASP.NET Web Parts exposed by <see cref="T:Microsoft.SharePoint.WebPartPages.SPLimitedWebPartManager" />.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPLimitedWebPartCollection : ReadOnlyCollectionBase
{
	private SPLimitedWebPartManager m_limitedManager;

	internal SPLimitedWebPartManager LimitedWebPartManager => m_limitedManager;

	/// <param name="index"></param>
	public System.Web.UI.WebControls.WebParts.WebPart this[int index] => (System.Web.UI.WebControls.WebParts.WebPart)base.InnerList[index];

	/// <param name="id"></param>
	public System.Web.UI.WebControls.WebParts.WebPart this[string id]
	{
		get
		{
			foreach (System.Web.UI.WebControls.WebParts.WebPart inner in base.InnerList)
			{
				if (inner == null)
				{
					continue;
				}
				if (string.Compare(inner.ID, id, ignoreCase: true, CultureInfo.InvariantCulture) == 0)
				{
					return inner;
				}
				if (inner is GenericWebPart)
				{
					Control childControl = ((GenericWebPart)inner).ChildControl;
					if (childControl != null && string.Compare(childControl.ID, id, ignoreCase: true, CultureInfo.InvariantCulture) == 0)
					{
						return inner;
					}
				}
			}
			return null;
		}
	}

	/// <param name="storageKey"></param>
	public System.Web.UI.WebControls.WebParts.WebPart this[Guid storageKey]
	{
		get
		{
			if (!TryGetWebPart(storageKey, out var webPart))
			{
				throw new ArgumentOutOfRangeException();
			}
			return webPart;
		}
	}

	internal SPLimitedWebPartCollection(SPLimitedWebPartManager limitedManager)
	{
		if (limitedManager == null)
		{
			throw new ArgumentNullException();
		}
		m_limitedManager = limitedManager;
	}

	/// <summary>Returns True if the specified Web Part is contained in the collection; otherwise returns False.</summary>
	/// <param name="value"></param>
	public bool Contains(System.Web.UI.WebControls.WebParts.WebPart value)
	{
		return base.InnerList.Contains(value);
	}

	/// <summary>Searches for the specified Web Part and, if found, returns the zero-based index of the first occurrence within the collection; otherwise returns -1.</summary>
	/// <param name="value"></param>
	public int IndexOf(System.Web.UI.WebControls.WebParts.WebPart value)
	{
		return base.InnerList.IndexOf(value);
	}

	/// <summary>Copies all of the Web Parts from the collection into a compatible one-dimensional array, starting at the specified index of the target array.</summary>
	/// <param name="array"></param>
	/// <param name="index"></param>
	public void CopyTo(System.Web.UI.WebControls.WebParts.WebPart[] array, int index)
	{
		base.InnerList.CopyTo(array, index);
	}

	internal int Add(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		int result = base.InnerList.Add(webPart);
		if (webPart is WebPart webPart2)
		{
			webPart2.LimitedWebPartManager = m_limitedManager;
		}
		return result;
	}

	internal void Remove(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		base.InnerList.Remove(webPart);
		if (webPart is WebPart webPart2)
		{
			webPart2.LimitedWebPartManager = null;
		}
	}

	internal void Clear()
	{
		foreach (System.Web.UI.WebControls.WebParts.WebPart inner in base.InnerList)
		{
			if (inner is WebPart webPart2)
			{
				webPart2.LimitedWebPartManager = null;
			}
		}
		base.InnerList.Clear();
	}

	internal bool TryGetWebPart(Guid storageKey, out System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		webPart = null;
		SPWebPartManager webPartManager = m_limitedManager.WebPartManager;
		foreach (System.Web.UI.WebControls.WebParts.WebPart inner in base.InnerList)
		{
			if (WSSProps.GetStorageKey(inner, webPartManager.AttachedProperties).Equals(storageKey))
			{
				webPart = inner;
				return true;
			}
		}
		return false;
	}
}
