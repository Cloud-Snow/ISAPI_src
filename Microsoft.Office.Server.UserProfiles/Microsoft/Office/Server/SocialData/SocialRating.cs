using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Contains properties representing a social rating, which is a specific piece of social data that ranks an entity on a scale of 0-5.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialRating : SocialData
{
	private int m_Rating;

	/// <summary>Gets the SocialRatingManager object that instantiated this SocialRating object.</summary>
	public new SocialRatingManager Manager => base.Manager as SocialRatingManager;

	/// <summary>Gets an integer value on a scale of 0-5 that represents the value of a social rating.</summary>
	public int Rating
	{
		get
		{
			return m_Rating / 20;
		}
		set
		{
			SocialRatingManager.ValidateRating(value);
			m_Rating = checked(value * 20);
		}
	}

	internal SocialRating(SocialRatingManager manager, UserProfile owner, Uri url, DateTime lastModifiedTime, int rating, string title)
		: base(manager, owner, url, lastModifiedTime, title)
	{
		m_Rating = rating;
	}

	/// <summary>Deletes the data in a social rating. </summary>
	protected override void DeleteData()
	{
		Manager.DeleteRating(base.Url);
	}

	/// <summary>Updates the social rating and changes the LastModifiedTime property.</summary>
	public void Update()
	{
		EnsureUpdateAllowed();
		base.LastModifiedTime = Manager.SetRating(base.Url, Rating);
	}
}
