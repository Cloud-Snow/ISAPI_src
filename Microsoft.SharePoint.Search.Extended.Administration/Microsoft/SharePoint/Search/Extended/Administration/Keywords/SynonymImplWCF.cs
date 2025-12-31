using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal class SynonymImplWCF : SearchSettingImplWCF<Synonym>, Synonym, SearchSetting, Describable, Identifiable, IComparable<Synonym>
{
	protected string term;

	public string Term
	{
		get
		{
			return term;
		}
		set
		{
			term = value;
			UpdateProperty();
		}
	}

	public SynonymExpansionType ExpansionType { get; private set; }

	public SynonymImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, string name, string term, string description, DateTime? start, DateTime? end, long id, DateTime lastChanged, SynonymExpansionType type)
		: base(serviceLocator, keyword, name, description, start, end, id, lastChanged)
	{
		this.term = term;
		ExpansionType = type;
	}

	public SynonymImplWCF(ServiceLocator<KeywordService> serviceLocator, Keyword keyword, SynonymDTO dto)
		: this(serviceLocator, keyword, dto.Name, dto.Term, dto.Description, dto.ValidFrom, dto.ValidTo, dto.Id, dto.LastChanged, dto.ExpansionType)
	{
	}

	public new int CompareTo(Synonym other)
	{
		return term.CompareTo(other.Term);
	}
}
