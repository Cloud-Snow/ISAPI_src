using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a synonym in the Enterprise Search keyword and best bet management system.</summary>
[DataContract]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Synonym
{
	[DataMember]
	internal string term;

	internal Keyword parentSpecialTerm;

	/// <summary>Gets or sets the synonym term.</summary>
	/// <returns>A string containing the synonym term.</returns>
	public string Term
	{
		get
		{
			return term;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Synonym", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInTerm);
			if (value != term)
			{
				term = value;
			}
		}
	}

	/// <summary>Deletes the synonym.</summary>
	public void Delete()
	{
		parentSpecialTerm.parent.searchAdminProxy.DropSynonym(this, parentSpecialTerm);
		parentSpecialTerm.Synonyms.Remove(this);
	}

	internal Synonym(string term, Keyword parentSpecialTerm)
	{
		Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parentSpecialTerm);
		this.parentSpecialTerm = parentSpecialTerm;
		Term = term;
	}
}
