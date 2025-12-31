using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Administration.Synonym" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SynonymCollection : IEnumerable
{
	internal Dictionary<string, Synonym> synonyms;

	private Keyword parentSpecialTerm;

	private bool isPopulated;

	internal Microsoft.Office.Server.Search.Administration.SpecialTermDatabase database;

	/// <summary>Gets a synonym from the collection, based on the specified keyword term.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Synonym" /> object representing the specified synonym.</returns>
	/// <param name="term">A string specifying the keyword term for the synonym.</param>
	public Synonym this[string term]
	{
		get
		{
			if (synonyms.ContainsKey(term))
			{
				return synonyms[term];
			}
			Synonym synonym = parentSpecialTerm.parent.searchAdminProxy.GetSynonym(term, parentSpecialTerm);
			synonym.parentSpecialTerm = parentSpecialTerm;
			synonyms.Add(term, synonym);
			return synonym;
		}
	}

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.Search.Administration.Synonym" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer representing the number of synonyms in the collection.</returns>
	public int Count
	{
		get
		{
			if (!isPopulated)
			{
				return parentSpecialTerm.parent.searchAdminProxy.GetSynonymsCountForSpecialTerm(parentSpecialTerm);
			}
			return synonyms.Count;
		}
	}

	/// <summary>Adds a keyword term to the synonym collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.Synonym" /> object.</returns>
	/// <param name="term">A string specifying the keyword term for the synonym.</param>
	public Synonym Create(string term)
	{
		Synonym synonym = new Synonym(term, parentSpecialTerm);
		parentSpecialTerm.parent.searchAdminProxy.AddSynonym(synonym, parentSpecialTerm);
		ULS.SendTraceTag(1684879215u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "New Synonym [{0}] created", synonym.Term);
		synonyms.Add(synonym.term, synonym);
		return synonym;
	}

	/// <summary>Returns an enumerator that can be used to access the items in the synonym collection.</summary>
	/// <returns>A System.Collections.IEnumerator object.</returns>
	public IEnumerator GetEnumerator()
	{
		return new SynonymsEnumerator(this);
	}

	internal void Remove(Synonym syn)
	{
		synonyms.Remove(syn.term);
	}

	internal SynonymCollection(Keyword parentSpecialTerm)
	{
		Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parentSpecialTerm);
		this.parentSpecialTerm = parentSpecialTerm;
		synonyms = new Dictionary<string, Synonym>();
		isPopulated = false;
	}

	internal Dictionary<string, Synonym>.Enumerator GetEnumeratorInternal()
	{
		EnsurePopulated();
		return synonyms.GetEnumerator();
	}

	private void EnsurePopulated()
	{
		if (!isPopulated)
		{
			Populate();
		}
	}

	private void Populate()
	{
		synonyms = parentSpecialTerm.parent.searchAdminProxy.GetSynonymsInfoSpecialTerm(parentSpecialTerm);
		isPopulated = true;
		if (synonyms == null)
		{
			return;
		}
		foreach (Synonym value in synonyms.Values)
		{
			value.parentSpecialTerm = parentSpecialTerm;
		}
	}
}
