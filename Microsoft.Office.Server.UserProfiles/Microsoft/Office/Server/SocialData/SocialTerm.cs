using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents a term that has been made available for social tagging. </summary>
[Obsolete("This class is obsolete")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialTerm
{
	private Term m_Term;

	private long m_Count;

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.Taxonomy.Term" /> in the term store that has been made available for social tagging.</summary>
	[Obsolete("This property is obsolete")]
	public Term Term
	{
		get
		{
			return m_Term;
		}
		private set
		{
			m_Term = value;
		}
	}

	[Obsolete("This property is obsolete")]
	public long Count
	{
		get
		{
			return m_Count;
		}
		private set
		{
			m_Count = value;
		}
	}

	internal SocialTerm(Term term, long count)
	{
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("count");
		}
		if (!term.IsAvailableForTagging)
		{
			throw new UserProfileException(StringResourceManager.GetString("SocialTag_Exception_3"));
		}
		Term = term;
		Count = count;
	}

	internal static int CompareByTermAscending(SocialTerm t1, SocialTerm t2)
	{
		return t1.Term.Name.CompareTo(t2.Term.Name);
	}

	internal static int CompareByTermDescending(SocialTerm t1, SocialTerm t2)
	{
		return t2.Term.Name.CompareTo(t1.Term.Name);
	}

	internal static int CompareByCountAscending(SocialTerm t1, SocialTerm t2)
	{
		return t1.Count.CompareTo(t2.Count);
	}

	internal static int CompareByCountDescending(SocialTerm t1, SocialTerm t2)
	{
		return t2.Count.CompareTo(t1.Count);
	}
}
