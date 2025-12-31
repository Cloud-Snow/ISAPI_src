using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface SynonymCollection : ICollection<Synonym>, IEnumerable<Synonym>, IEnumerable
{
	Synonym this[string synonymTerm] { get; }

	IEnumerator<Synonym> GetEnumerator(SynonymSortField sortField, SortDirection sortDirection, int offset, int count);

	IEnumerator<Synonym> GetEnumerator(SynonymSortField sortField, SortDirection sortDirection);

	IEnumerator<Synonym> GetEnumerator(SynonymSortField sortField);

	IEnumerator<Synonym> GetEnumerator(int offset, int count);

	Synonym AddSynonym(string synonym);

	Synonym AddSynonym(string synonym, SynonymExpansionType type);

	Synonym AddSynonym(string synonym, string term);

	Synonym AddSynonym(string synonym, string term, SynonymExpansionType type);

	Synonym AddSynonym(string synonym, string term, string description);

	Synonym AddSynonym(string synonym, string term, string description, SynonymExpansionType type);

	Synonym AddSynonym(string synonym, string term, string description, DateTime? start, DateTime? end);

	Synonym AddSynonym(string synonym, string term, string description, DateTime? start, DateTime? end, SynonymExpansionType type);

	Synonym AddSynonym(string synonym, string term, string description, DateTime? start, DateTime? end, Context context);

	Synonym AddSynonym(string synonym, string term, string description, DateTime? start, DateTime? end, Context context, SynonymExpansionType type);

	Synonym AddSynonym(string synonym, DateTime? start, DateTime? end);

	Synonym AddSynonym(string synonym, DateTime? start, DateTime? end, SynonymExpansionType type);

	Synonym AddSynonym(string synonym, Context context);

	Synonym AddSynonym(string synonym, Context context, SynonymExpansionType type);

	Synonym GetSynonym(string synonym);

	bool ContainsSynonym(string synonym);

	bool RemoveSynonym(string synonym);
}
