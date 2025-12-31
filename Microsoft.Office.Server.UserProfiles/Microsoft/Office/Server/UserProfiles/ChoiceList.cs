using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides methods to search, remove, and rename vocabulary terms for user profile properties. </summary>
[Obsolete("Use CoreProperty TermSet to load the taxonomy for a Profile property.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ChoiceList
{
	internal CoreProperty m_Property;

	/// <summary>Initializes a new instance of a <see cref="T:Microsoft.Office.Server.UserProfiles.ChoiceList" /> class.</summary>
	/// <param name="property">The user profile property that has a choice list associated with it.</param>
	public ChoiceList(Property property)
	{
		if (!property.IsTaxonomic)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_ChoiceList_cs2"));
		}
		m_Property = property.SubtypeProperty.CoreProperty;
	}

	internal ChoiceList(CoreProperty coreProperty)
	{
		m_Property = coreProperty;
	}

	/// <summary>Gets all vocabulary terms in this choice list. Optionally refreshes the list from the user profile store.</summary>
	/// <returns>An array of all vocabulary terms in this choice list.</returns>
	/// <param name="refresh">Indicates whether the items should be refreshed from the user profile store.</param>
	public string[] GetAllTerms(bool refresh)
	{
		List<string> list = new List<string>();
		TermSet termSet = m_Property.TermSet;
		if (termSet != null)
		{
			TermCollection allTerms = termSet.GetAllTerms();
			foreach (Term item in allTerms)
			{
				list.Add(item.Name);
			}
		}
		return list.ToArray();
	}

	/// <summary>Searches for vocabulary items that match the specified pattern.</summary>
	/// <returns>An array of vocabulary items that match the specified pattern.</returns>
	/// <param name="search">The string to search for.</param>
	/// <param name="option">One of the following:ChoiceListSearchOption.Contains ChoiceListSearchOption.StartsWithChoiceListSearchOption.ExactMatch</param>
	public string[] FindTerms(string search, ChoiceListSearchOption option)
	{
		if (search == null)
		{
			throw new ArgumentNullException("search");
		}
		if (search.Length > 250)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_ChoiceList_cs1"));
		}
		List<string> list = new List<string>();
		TermSet termSet = m_Property.TermSet;
		TermCollection termCollection = ((termSet == null) ? m_Property.UserProfileApplicationProxy.GetTaxonomySession(m_Property.PartitionID).GetTerms(search, trimUnavailable: true) : termSet.GetTerms(search, trimUnavailable: true));
		foreach (Term item in termCollection)
		{
			list.Add(item.Name);
		}
		return list.ToArray();
	}

	/// <summary>Adds a vocabulary item to the choice list.</summary>
	/// <param name="newTerm">The new vocabulary item to add.</param>
	public void Add(string newTerm)
	{
		if (newTerm == null)
		{
			throw new ArgumentNullException("newTerm");
		}
		newTerm = newTerm.Trim();
		TermSet termSet = m_Property.TermSet;
		if (termSet != null)
		{
			termSet.CreateTerm(newTerm, m_Property.DefaultLanguage);
			termSet.TermStore.CommitAll();
		}
	}

	/// <summary>Renames a vocabulary item with the new name.</summary>
	/// <param name="oldTerm">The vocabulary item to rename.</param>
	/// <param name="newTerm">The new name for the vocabulary item.</param>
	public void Rename(string oldTerm, string newTerm)
	{
		if (oldTerm == null)
		{
			throw new ArgumentNullException("oldTerm");
		}
		if (newTerm == null)
		{
			throw new ArgumentNullException("newTerm");
		}
		newTerm = newTerm.Trim();
		if (oldTerm.Equals(newTerm, StringComparison.OrdinalIgnoreCase) || string.IsNullOrEmpty(newTerm))
		{
			return;
		}
		TermSet termSet = m_Property.TermSet;
		if (termSet != null)
		{
			TermCollection terms = termSet.GetTerms(oldTerm, trimUnavailable: true);
			foreach (Term item in terms)
			{
				if (item.Name == oldTerm)
				{
					item.CreateLabel(newTerm, m_Property.DefaultLanguage, isDefault: true);
					item.Labels[oldTerm].Delete();
				}
			}
		}
		m_Property.UserProfileApplicationProxy.GetTaxonomySession(m_Property.PartitionID).DefaultKeywordsTermStore.CommitAll();
	}

	/// <summary>Deletes the specified vocabulary item from the choice list.</summary>
	/// <param name="oldTerm">The vocabulary item to delete.</param>
	public void Remove(string oldTerm)
	{
		if (oldTerm == null)
		{
			throw new ArgumentNullException("oldTerm");
		}
		oldTerm = oldTerm.Trim();
		TermSet termSet = m_Property.TermSet;
		if (termSet == null)
		{
			return;
		}
		TermCollection terms = termSet.GetTerms(oldTerm, trimUnavailable: true);
		foreach (Term item in terms)
		{
			item.Delete();
		}
	}
}
