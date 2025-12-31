using System;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal sealed class SynonymDTO : SearchSettingDTO
{
	[DataMember]
	public string Term;

	[DataMember]
	public long? ContextId;

	[DataMember]
	public SynonymExpansionType ExpansionType;

	public SynonymDTO(long keywordid, string name, string term, string description, long id, DateTime changed, SearchSettingGroupDTO group, long? contextid, DateTime? startDate, DateTime? endDate, SynonymExpansionType type)
		: base(keywordid, name, description, id, changed, group, startDate, endDate)
	{
		Term = term;
		ContextId = contextid;
		ExpansionType = type;
	}

	public SynonymDTO(Synonym synonym)
		: this(synonym.Keyword.Id, synonym.Name, synonym.Term, synonym.Description, synonym.Id, synonym.LastChanged, new SearchSettingGroupDTO(synonym.Keyword.Group), null, synonym.StartDate, synonym.EndDate, synonym.ExpansionType)
	{
	}
}
