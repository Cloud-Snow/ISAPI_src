using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPListItemInfo
{
	public string Url { get; set; }

	public int Id { get; set; }

	public string Title { get; set; }

	public bool IsFolder { get; set; }

	internal SPListItemInfo(string url, int id, string title, bool isFolder)
	{
		Url = url;
		Id = id;
		Title = title;
		IsFolder = isFolder;
	}
}
