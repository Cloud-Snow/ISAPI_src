using System;
using System.Globalization;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint;

[ClientCallableType(Name = "AppTile", ServerTypeId = "{C84B5B09-0AB8-43F0-8A01-6A7A2EC4C7B9}")]
internal abstract class SPAppTile : IComparable<SPAppTile>
{
	internal static readonly int InvalidChildCount = -1;

	private string title;

	private string thumbnail;

	private string target;

	private string lastModified;

	private int childCount;

	[ClientCallable(Name = "AppType")]
	internal abstract AppType AppType { get; }

	[ClientCallableProperty(SetProperty = false)]
	internal string Title
	{
		get
		{
			return title;
		}
		set
		{
			title = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	internal string Thumbnail
	{
		get
		{
			return thumbnail;
		}
		set
		{
			thumbnail = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	internal string Target
	{
		get
		{
			return target;
		}
		set
		{
			target = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	internal string LastModified
	{
		get
		{
			return lastModified;
		}
		set
		{
			lastModified = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	internal int ChildCount
	{
		get
		{
			return childCount;
		}
		set
		{
			childCount = value;
		}
	}

	private short AppTileOrder
	{
		get
		{
			short num = 0;
			switch (AppType)
			{
			case AppType.Doclib:
				return 0;
			case AppType.List:
				return 1;
			case AppType.Tenant:
			case AppType.Instance:
			case AppType.Feature:
			case AppType.CommonList:
				return 2;
			default:
				ULS.ShipAssertTag(5269146u, ULSCat.msoulscat_WSS_General, false, "Unknown app type.");
				return -1;
			}
		}
	}

	internal SPAppTile()
	{
	}

	int IComparable<SPAppTile>.CompareTo(SPAppTile other)
	{
		int num = -1;
		if (other == null)
		{
			return -1;
		}
		if (AppTileOrder < other.AppTileOrder)
		{
			return -1;
		}
		if (AppTileOrder > other.AppTileOrder)
		{
			return 1;
		}
		return (string.Compare(Title, other.Title, ignoreCase: true, CultureInfo.CurrentUICulture) >= 0) ? 1 : (-1);
	}
}
