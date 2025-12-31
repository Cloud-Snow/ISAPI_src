using System;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents a synopsis of information about an audience, such as the name and GUID, and whether the audience is still valid.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AudienceNameID
{
	private Guid globalAudienceID;

	private string dlID;

	private string sharePointGroupName;

	private AudienceType audienceType;

	private string audienceName;

	private bool isValid;

	private string audienceID;

	/// <summary>Gets the global audience identifier. </summary>
	/// <returns>The GUID of the global rules-based Audience object represented by the AudienceNameID object.</returns>
	public Guid GlobalAudienceID => globalAudienceID;

	/// <summary>Gets the name that identifies the distribution list associated with the audience.</summary>
	/// <returns>A string that contains the name of the distribution list that is associated with the Audience object represented by the AudienceNameID object.</returns>
	public string DLDistinguishedName => dlID;

	public string SharePointGroupName => sharePointGroupName;

	/// <summary>Gets the GUID for the audience.</summary>
	/// <returns>A string that contains the GUID for the audience.</returns>
	public string AudienceID => audienceID;

	/// <summary>Gets the name of the audience.</summary>
	/// <returns>A string that contains the audience name.</returns>
	public string AudienceName => audienceName;

	/// <summary>Gets the type of the audience.</summary>
	/// <returns>A value of the AudienceType enumerator.</returns>
	public AudienceType AudienceType => audienceType;

	/// <summary>Gets a flag that indicates whether the audience is valid.</summary>
	/// <returns>A Boolean value. true if the audience is still valid; otherwise, false.</returns>
	public bool IsValid => isValid;

	internal AudienceNameID(Guid audienceID, string audienceName, bool isValid)
	{
		globalAudienceID = audienceID;
		this.audienceName = audienceName;
		this.isValid = isValid;
		audienceType = AudienceType.Global;
		this.audienceID = globalAudienceID.ToString();
	}

	internal AudienceNameID(string dlDistinguishedName, string audienceName, bool isValid)
	{
		dlID = dlDistinguishedName;
		this.audienceName = audienceName;
		this.isValid = isValid;
		audienceType = AudienceType.DL;
		audienceID = dlID;
	}

	internal AudienceNameID(SPGroup group, bool isValid)
	{
		sharePointGroupName = group.Name;
		audienceName = group.Name;
		this.isValid = isValid;
		audienceType = AudienceType.SharePointGroup;
		audienceID = sharePointGroupName;
	}
}
