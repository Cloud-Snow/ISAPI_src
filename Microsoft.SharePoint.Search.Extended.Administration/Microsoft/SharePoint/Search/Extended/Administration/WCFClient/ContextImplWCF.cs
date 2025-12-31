using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class ContextImplWCF : WCFAwareDomainObject<ServiceLocator<KeywordService>, KeywordService>, Context, IComparable<Context>, Describable, Identifiable, Updatable
{
	private string name;

	private string description;

	public ICollection<SearchSetting> SearchSettings => domainObjectFactory.CreateSearchSettingWithKeywordCollection<SearchSetting>(Group, serviceLocator, null, global: false, this);

	public SearchSettingGroup Group { get; private set; }

	public AggregateContextExpression ContextExpression { get; private set; }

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

	private ContextImplWCF(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, long id, string name, string description, DateTime changed)
		: base(serviceLocator, id, changed)
	{
		this.name = name;
		this.description = description;
		Group = group;
	}

	public ContextImplWCF(SearchSettingGroup group, ServiceLocator<KeywordService> serviceLocator, ContextDTO dto)
		: this(group, serviceLocator, dto.Id, dto.Name, dto.Description, dto.LastChanged)
	{
		if (dto.ContextExpressionRoot != null)
		{
			ContextExpression = (AggregateContextExpression)domainObjectFactory.CreateContextExpression(dto.ContextExpressionRoot, this, serviceLocator);
		}
	}

	public int CompareTo(Context other)
	{
		if (other == null)
		{
			throw new ArgumentNullException("The context cannot be null");
		}
		return name.CompareTo(other.Name);
	}

	public void UpdateProperty()
	{
		Func<ContextDTO> target = () => base.Service.UpdateContext(new ContextDTO(this));
		base.LastChanged = interceptor.Execute(target).LastChanged.ToLocalTime();
	}

	public bool Evaluate(QueryContext qc)
	{
		if (qc == null)
		{
			throw new ArgumentNullException("The query context cannot be null");
		}
		if (ContextExpression != null)
		{
			return ContextExpression.Evaluate(qc);
		}
		return false;
	}

	public AggregateContextExpression AddAndExpression()
	{
		return AddAggregateContextExpression(ExpressionTypes.AND);
	}

	public AggregateContextExpression AddOrExpression()
	{
		return AddAggregateContextExpression(ExpressionTypes.OR);
	}

	public AggregateContextExpression AddNotExpression()
	{
		return AddAggregateContextExpression(ExpressionTypes.NOT);
	}

	public AggregateContextExpression AddAggregateContextExpression(ExpressionTypes type)
	{
		ContextExpressionDTO dto = interceptor.Execute(() => base.Service.CreateAggregateContextExpressionRoot(new ContextDTO(this), type));
		return ContextExpression = (AggregateContextExpression)domainObjectFactory.CreateContextExpression(dto, this, serviceLocator);
	}
}
