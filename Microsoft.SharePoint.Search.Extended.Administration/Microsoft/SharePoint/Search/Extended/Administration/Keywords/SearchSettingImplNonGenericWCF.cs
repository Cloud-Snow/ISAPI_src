using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal abstract class SearchSettingImplNonGenericWCF : WCFAwareDomainObject<ServiceLocator<KeywordService>, KeywordService>, SearchSetting, Describable, Identifiable, Updatable
{
	private string name;

	private DateTime? start;

	private DateTime? end;

	private string description;

	private readonly ContextCollection contexts;

	public Keyword Keyword { get; private set; }

	public SearchSettingGroup Group { get; private set; }

	public DateTime? StartDate
	{
		get
		{
			return start;
		}
		set
		{
			start = value;
			UpdateProperty();
		}
	}

	public DateTime? EndDate
	{
		get
		{
			return end;
		}
		set
		{
			end = value;
			UpdateProperty();
		}
	}

	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			name = value;
			UpdateProperty();
		}
	}

	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			description = value;
			UpdateProperty();
		}
	}

	public ContextCollection Contexts => contexts;

	protected SearchSettingImplNonGenericWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, string name, string description, DateTime? start, DateTime? end, long id, DateTime change)
		: base(serviceLocator, id, change)
	{
		Keyword = keyword;
		this.name = name;
		this.description = description;
		this.start = start;
		this.end = end;
		Group = keyword.Group;
		contexts = domainObjectFactory.CreateContextCollection(keyword.Group, serviceLocator, null, this);
	}

	public void UpdateProperty()
	{
		Func<SearchSettingDTO> target = () => base.Service.UpdateSearchSetting(dtoFactory.CreateSearchSettingDTO(this));
		base.LastChanged = interceptor.Execute(target).LastChanged.ToLocalTime();
		((KeywordImplWCF)Keyword).LastChanged = base.LastChanged;
	}

	public void AttachContext(Context cx)
	{
		base.LastChanged = interceptor.Execute(() => base.Service.AttachContextToSearchSetting(base.Id, cx.Id)).ToLocalTime();
	}

	public void DetachContext(Context cx)
	{
		base.LastChanged = interceptor.Execute(() => base.Service.DetachContextFromSearchSetting(base.Id, cx.Id)).ToLocalTime();
	}

	public void DetachContexts()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DetachContextsFromSearchSetting(base.Id);
		});
	}

	public int CompareTo(SearchSetting other)
	{
		return Name.CompareTo(other.Name);
	}
}
