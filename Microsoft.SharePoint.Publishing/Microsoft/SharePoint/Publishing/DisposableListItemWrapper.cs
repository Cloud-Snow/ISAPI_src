using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>The members of this namespace or class are reserved for internal use and are not intended to be used directly from your code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class DisposableListItemWrapper : ListItemWrapper, IDisposable
{
	private bool isDisposed;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	~DisposableListItemWrapper()
	{
		dispose(isDisposing: false);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public void Dispose()
	{
		dispose(isDisposing: true);
		GC.SuppressFinalize(this);
	}

	private void dispose(bool isDisposing)
	{
		if (!isDisposed)
		{
			if (isDisposing)
			{
				ListItem.Web.Close();
				ListItem.Web.Site.Close();
			}
			isDisposed = true;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected DisposableListItemWrapper()
	{
	}
}
