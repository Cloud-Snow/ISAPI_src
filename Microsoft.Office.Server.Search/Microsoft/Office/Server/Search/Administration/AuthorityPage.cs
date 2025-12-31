using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents an authoritative page for Enterprise Search. </summary>
[DataContract]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AuthorityPage
{
	private Uri url;

	private float level;

	private AuthorityPageStatus status;

	internal AuthorityPageCollection parent;

	/// <summary>Gets the URL for an authoritative page.</summary>
	/// <returns>A System.Uri object representing the URL of the authoritative page.</returns>
	[DataMember]
	public Uri Url
	{
		get
		{
			return url;
		}
		private set
		{
			url = value;
		}
	}

	/// <summary>Gets or sets the authority level setting for an authoritative page.</summary>
	/// <returns>A floating-point number that specifies the level value. Must be 0, 1, or 2.</returns>
	[DataMember]
	public float Level
	{
		get
		{
			return level;
		}
		set
		{
			level = value;
		}
	}

	/// <summary>Gets information about the status of an authoritative page.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.AuthorityPageStatus" /> enumeration describing the status of the authoritative page.</returns>
	[DataMember]
	public AuthorityPageStatus Status
	{
		get
		{
			return status;
		}
		private set
		{
			status = value;
		}
	}

	internal AuthorityPage(AuthorityPageCollection parent, string urlString, float level)
	{
		this.parent = parent;
		url = new Uri(urlString);
		this.level = level;
		status = AuthorityPageStatus.StatusNotInitialized;
	}

	internal void UpdateInternal(float lvl, AuthorityPageStatus stat)
	{
		level = lvl;
		status = stat;
	}

	internal void UpdateStatus(AuthorityPageStatus stat)
	{
		status = stat;
	}

	/// <summary>Deletes the authoritative page.</summary>
	public void Delete()
	{
		parent.Remove(this);
	}
}
