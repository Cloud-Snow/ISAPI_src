using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a keyword in the Enterprise Search keyword and best bet management system.</summary>
[DataContract]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Keyword
{
	[DataMember]
	internal int id = -1;

	[DataMember]
	internal string term;

	[DataMember]
	internal string contact;

	[DataMember]
	internal DateTime startDate;

	[DataMember]
	internal DateTime endDate;

	[DataMember]
	internal DateTime reviewDate;

	[DataMember]
	internal string definition;

	private BestBetCollection bestBets;

	private SynonymCollection synonyms;

	private bool isChanged;

	private bool isBacked;

	private bool bestBetsPopulated;

	private bool synonymsPopulated;

	internal Keywords parent;

	/// <summary>Gets or sets the keyword term.</summary>
	/// <returns>A string containing the keyword term.</returns>
	public string Term
	{
		get
		{
			ThrowIfNotBacked();
			return term;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
			ThrowIfNotBacked();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Keyword", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeNull | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeEmpty | Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInTerm);
			if (value != term)
			{
				isChanged = true;
				term = value;
			}
		}
	}

	/// <summary>Gets or sets the definition for the keyword.</summary>
	/// <returns>A string that contains the keyword's definition.</returns>
	public string Definition
	{
		get
		{
			ThrowIfNotBacked();
			return definition;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
			ThrowIfNotBacked();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Definition", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInDescription);
			if (value != definition)
			{
				isChanged = true;
				definition = value;
			}
		}
	}

	/// <summary>Gets or sets the contact name for the keyword.</summary>
	/// <returns>A string that contains the contact name.</returns>
	public string Contact
	{
		get
		{
			ThrowIfNotBacked();
			return contact;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
			ThrowIfNotBacked();
			Microsoft.Office.Server.Search.DataVerification.ThrowIfInvalidString(value, "Contact", Microsoft.Office.Server.Search.StringRestrictions.MustNotBeTooLong, Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.MaxCharactersInSourceTitle);
			if (value != contact)
			{
				isChanged = true;
				contact = value;
			}
		}
	}

	/// <summary>Gets or sets the activation date for the keyword.</summary>
	/// <returns>A System.DateTime value that represents the activation date.</returns>
	public DateTime StartDate
	{
		get
		{
			ThrowIfNotBacked();
			return startDate;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
			ThrowIfNotBacked();
			if (value != startDate)
			{
				ThrowIfNotBacked();
				isChanged = true;
				startDate = value;
			}
		}
	}

	/// <summary>Gets or sets the keyword's expiration date.</summary>
	/// <returns>A System.DateTime value that represents the expiration date.</returns>
	public DateTime EndDate
	{
		get
		{
			ThrowIfNotBacked();
			return endDate;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
			ThrowIfNotBacked();
			if (value != endDate)
			{
				isChanged = true;
				endDate = value;
			}
		}
	}

	/// <summary>Gets or sets the review date for the keyword.</summary>
	/// <returns>A System.DateTime value that represents the review date.</returns>
	public DateTime ReviewDate
	{
		get
		{
			ThrowIfNotBacked();
			return reviewDate;
		}
		set
		{
			Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
			ThrowIfNotBacked();
			if (value != reviewDate)
			{
				isChanged = true;
				reviewDate = value;
			}
		}
	}

	/// <summary>Gets the collection of best bets associated with the keyword.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.BestBetCollection" /> object representing the collection of best bets.</returns>
	public BestBetCollection BestBets
	{
		get
		{
			ThrowIfNotBacked();
			if (!bestBetsPopulated)
			{
				bestBets = new BestBetCollection(this);
				bestBetsPopulated = true;
			}
			return bestBets;
		}
		internal set
		{
			bestBets = value;
			bestBetsPopulated = true;
		}
	}

	/// <summary>Gets the synonyms associated with the keyword.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.SynonymCollection" /> object representing a collection of synonyms.</returns>
	public SynonymCollection Synonyms
	{
		get
		{
			ThrowIfNotBacked();
			if (!synonymsPopulated)
			{
				synonyms = new SynonymCollection(this);
				synonymsPopulated = true;
			}
			return synonyms;
		}
		internal set
		{
			synonyms = value;
			synonymsPopulated = true;
		}
	}

	/// <summary>Deletes the keyword.</summary>
	public void Delete()
	{
		Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
		ThrowIfNotBacked();
		parent.searchAdminProxy.DropSpecialTerm(this);
		parent.AllKeywords.Remove(this);
		isBacked = false;
	}

	/// <summary>Updates a keyword with the specified changes.</summary>
	public void Update()
	{
		Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
		ThrowIfNotBacked();
		if (isChanged)
		{
			parent.searchAdminProxy.SetSpecialTermInfo(this, parent.SiteID.ToString());
			isChanged = false;
		}
	}

	internal Keyword(string term, DateTime startDate, Keywords parent)
	{
		Initialize(term, parent);
		isBacked = true;
		StartDate = startDate;
		EndDate = DateTime.MaxValue;
		ReviewDate = DateTime.MaxValue;
	}

	internal Keyword(int id, string term, string contact, DateTime startDate, DateTime endDate, DateTime reviewDate, string definition, Keywords parent, bool isChanged, bool isBacked)
	{
		Initialize(term, parent);
		this.id = id;
		this.contact = contact;
		StartDate = startDate;
		EndDate = endDate;
		ReviewDate = reviewDate;
		this.definition = definition;
		this.isChanged = isChanged;
		this.isBacked = isBacked;
	}

	internal Keyword Clone()
	{
		return new Keyword(id, term, contact, startDate, endDate, reviewDate, definition, parent, isChanged, isBacked);
	}

	private void ThrowIfNotBacked()
	{
		if (!isBacked)
		{
			ULS.SendTraceTag(1684878965u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpecialTerm_NotFound));
		}
	}

	private void Initialize(string term, Keywords parent)
	{
		Microsoft.Office.Server.Search.Administration.SpecialTermsCommon.ThrowIfParentIsNull(parent);
		this.parent = parent;
		Term = term;
		if (this.parent != null)
		{
			Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSiteAuditor(this.parent.OwningSite);
		}
	}
}
