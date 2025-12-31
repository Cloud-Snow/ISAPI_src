using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a best bet in the Enterprise Search keyword and best bet management system.</summary>
[DataContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class BestBet
{
	[DataMember]
	internal int id;

	[DataMember]
	internal string title;

	[DataMember]
	internal Uri url;

	[DataMember]
	internal string description;

	internal KeywordCollection parentSpecialTerms;

	private Keywords parent;

	private bool isChanged;

	/// <summary>Gets or sets the title for a best bet.</summary>
	/// <returns>A string that contains the best bet title.</returns>
	public string Title
	{
		get
		{
			return title;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Title", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInTitle);
			if (value != title)
			{
				isChanged = true;
				title = value;
			}
		}
	}

	/// <summary>Gets or sets the text description for a best bet.</summary>
	/// <returns>A string that contains the description.</returns>
	public string Description
	{
		get
		{
			return description;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Description", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInDescription);
			if (value != description)
			{
				isChanged = true;
				description = value;
			}
		}
	}

	/// <summary>Gets or sets the URL for the best bet.</summary>
	/// <returns>A System.Uri object representing the best bet's URL.</returns>
	public Uri Url
	{
		get
		{
			return url;
		}
		set
		{
			if (null == value)
			{
				throw new ArgumentNullException("value");
			}
			if (value != url || value.Fragment != url.Fragment)
			{
				isChanged = true;
				url = value;
			}
		}
	}

	/// <summary>Gets the collection of parent keywords associated with the best bet.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.KeywordCollection" /> object representing a collection of keywords.</returns>
	public KeywordCollection ParentKeywords => parentSpecialTerms;

	internal Keywords Parent
	{
		get
		{
			return parent;
		}
		set
		{
			parent = value;
		}
	}

	/// <summary>Updates a best bet with the specified changes.</summary>
	public void Update()
	{
		if (isChanged)
		{
			parent.searchAdminProxy.SetBestBetInfo(this, Parent.SiteID.ToString());
			isChanged = false;
		}
	}

	internal BestBet(string title, string description, Uri url, Keyword parentSpecialTerm, Keywords parent)
	{
		Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
		this.parent = parent;
		Title = title;
		Description = description;
		Url = url;
		parentSpecialTerms = new KeywordCollection(this);
		if (parentSpecialTerm != null)
		{
			parentSpecialTerms.specialTerms.Add(parentSpecialTerm.Term, parentSpecialTerm);
		}
	}
}
