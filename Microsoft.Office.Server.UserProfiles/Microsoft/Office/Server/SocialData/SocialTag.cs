using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents a social tag, consisting of a URI and a term from the taxonomy term store. </summary>
[Obsolete("This class is deprecated")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialTag : SocialData
{
	private Term m_Term;

	private Guid m_TermID;

	private string m_InputTermLabel;

	private bool m_IsPrivate;

	internal Guid TermID => m_TermID;

	internal string InputTermLabel
	{
		get
		{
			if (m_InputTermLabel != null)
			{
				return m_InputTermLabel;
			}
			return Term.Name;
		}
	}

	/// <summary>Gets the SocialTagManager object that instantiated this SocialTag object.</summary>
	[Obsolete("this method is deprecated")]
	public new SocialTagManager Manager => base.Manager as SocialTagManager;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Taxonomy.Term" /> object stored in the social tag.</summary>
	[Obsolete("this method is deprecated")]
	public Term Term
	{
		get
		{
			if (m_Term == null)
			{
				m_Term = Manager.GetTermForTermID(m_TermID);
				if (m_Term == null)
				{
					throw new UserProfileException(StringResourceManager.GetString("SocialTag_Exception_3"));
				}
			}
			return m_Term;
		}
	}

	/// <summary>Gets s Boolean value indicating whether a social tag is private and therefore visible only to the owner.</summary>
	[Obsolete("this method is deprecated")]
	public bool IsPrivate => m_IsPrivate;

	internal SocialTag(SocialTagManager manager, UserProfile owner, Uri url, DateTime lastModifiedTime, Term term, string title, bool isPrivate)
		: base(manager, owner, url, lastModifiedTime, title)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
		if (!term.IsAvailableForTagging)
		{
			throw new UserProfileException(StringResourceManager.GetString("SocialTag_Exception_3"));
		}
		if (isPrivate && !owner.IsSelf && !Manager.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		m_Term = term;
		m_TermID = term.Id;
		m_IsPrivate = isPrivate;
	}

	internal SocialTag(SocialTagManager manager, UserProfile owner, Uri url, DateTime lastModifiedTime, Term term, string title)
		: this(manager, owner, url, lastModifiedTime, term, title, isPrivate: false)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
	}

	internal SocialTag(SocialTagManager manager, UserProfile owner, Uri url, DateTime lastModifiedTime, Guid termID, string inputTermLabel, string title, bool isPrivate)
		: base(manager, owner, url, lastModifiedTime, title)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
		if (isPrivate && !owner.IsSelf && !Manager.IsSocialAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		m_TermID = termID;
		m_InputTermLabel = inputTermLabel;
		m_IsPrivate = isPrivate;
	}

	/// <summary>Deletes the data in a social tag. </summary>
	protected override void DeleteData()
	{
		Manager.DeleteTag(base.Url, Term);
	}

	internal static int CompareByTermAscending(SocialTag t1, SocialTag t2)
	{
		return t1.Term.Name.CompareTo(t2.Term.Name);
	}

	internal static int CompareByTermDescending(SocialTag t1, SocialTag t2)
	{
		return t2.Term.Name.CompareTo(t1.Term.Name);
	}

	/// <summary>If the social tag has been changed, updates the <see cref="P:Microsoft.Office.Server.SocialData.SocialData.LastModifiedTime" /> property of the social tag.</summary>
	[Obsolete("this method is deprecated")]
	public void Update()
	{
		EnsureUpdateAllowed();
		base.LastModifiedTime = Manager.UpdateTag(base.Url, m_TermID, null, m_IsPrivate);
	}
}
