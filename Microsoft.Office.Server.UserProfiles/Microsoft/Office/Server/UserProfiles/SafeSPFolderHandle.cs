using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal class SafeSPFolderHandle : IDisposable
{
	private SPFolder folder;

	internal SPFolder Folder => folder;

	internal SafeSPFolderHandle(SPFolder folder)
	{
		this.folder = folder;
	}

	public void Dispose()
	{
		GC.SuppressFinalize(this);
		if (folder == null)
		{
			return;
		}
		if (folder.ParentWeb != null)
		{
			if (folder.ParentWeb.Site != null)
			{
				folder.ParentWeb.Site.Close();
			}
			folder.ParentWeb.Close();
		}
		folder = null;
	}
}
