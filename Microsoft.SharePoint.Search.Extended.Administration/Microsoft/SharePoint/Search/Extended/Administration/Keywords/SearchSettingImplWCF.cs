using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal abstract class SearchSettingImplWCF<T> : SearchSettingImplNonGenericWCF, IComparable<T> where T : SearchSetting
{
	protected SearchSettingImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, string name, string description, DateTime? start, DateTime? end, long id, DateTime change)
		: base(serviceLocator, keyword, name, description, start, end, id, change)
	{
	}

	public int CompareTo(T other)
	{
		return base.Name.CompareTo(other.Name);
	}
}
