using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class SearchSettingImplCollectionRichWCFImpl<T> : SearchSettingImplCollectionWCF<T> where T : SearchSetting
{
	public SearchSettingImplCollectionRichWCFImpl(Keyword keyword, ServiceLocator<KeywordService> serviceLocator)
		: this(keyword, serviceLocator, (string)null)
	{
	}

	public SearchSettingImplCollectionRichWCFImpl(Keyword keyword, ServiceLocator<KeywordService> serviceLocator, string filter)
		: base(keyword, serviceLocator, filter)
	{
	}

	public override IEnumerator<T> GetEnumerator()
	{
		throw new NotImplementedException();
	}
}
