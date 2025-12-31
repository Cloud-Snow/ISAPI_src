using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class ManagedResultImplWCF<T> : SearchSettingImplWCF<T>, ManagedResult, SearchSetting, Describable, Identifiable where T : ManagedResult
{
	private Uri uri;

	private string teaser;

	private string teaserContentType;

	private short position;

	public Uri Uri
	{
		get
		{
			return uri;
		}
		set
		{
			uri = value;
			UpdateProperty();
		}
	}

	public string Teaser
	{
		get
		{
			return teaser;
		}
		set
		{
			teaser = value;
			UpdateProperty();
		}
	}

	public string TeaserContentType
	{
		get
		{
			return teaserContentType;
		}
		set
		{
			teaserContentType = value;
			UpdateProperty();
		}
	}

	public short Position
	{
		get
		{
			return position;
		}
		set
		{
			position = value;
			UpdateProperty();
		}
	}

	internal ManagedResultImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, long id, DateTime change, string name, string description, string teaser, string teaserContentType, Uri uri, short? position, DateTime? start, DateTime? end)
		: base(serviceLocator, keyword, name, description, start, end, id, change)
	{
		this.uri = uri;
		this.teaser = teaser;
		this.teaserContentType = teaserContentType;
		this.position = (((int?)position).HasValue ? position.Value : short.MaxValue);
	}

	public int CompareTo(ManagedResult other)
	{
		return base.Name.CompareTo(other.Name);
	}
}
