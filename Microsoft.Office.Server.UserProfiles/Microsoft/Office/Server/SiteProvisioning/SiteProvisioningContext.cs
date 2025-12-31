using System;
using System.Runtime.Serialization;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.SiteProvisioning;

[Serializable]
internal class SiteProvisioningContext : ISerializable
{
	internal int CompatibilityLevel { get; set; }

	internal SPContentDatabase ContentDatabase { get; set; }

	internal Guid CorrelationId { get; set; }

	internal string DenyPermissionsMaskGroupId { get; set; }

	internal string Description { get; set; }

	internal Uri DesiredAbsoluteUri { get; set; }

	internal int Lcid { get; set; }

	internal int RetryCount { get; set; }

	internal string Owner { get; set; }

	internal string OwnerEmail { get; set; }

	internal string OwnerName { get; set; }

	internal string QuotaTemplate { get; set; }

	internal SPSite RootSite { get; set; }

	internal Uri RootSiteUri { get; set; }

	internal string SecondaryOwner { get; set; }

	internal string Title { get; set; }

	internal string WebTemplate { get; set; }

	internal Type ManagerType { get; set; }

	internal bool CreateWithoutSiteMaster { get; set; }

	protected byte ProvCtxVersion { get; set; }

	internal bool ShareByEmailEnabled { get; set; }

	internal bool IsShareByEmailGuestUser { get; set; }

	internal Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext TimerJobContext { get; set; }

	internal SiteProvisioningContext(SPSite rootSite, SPContentDatabase contentDatabase, int retryCount, int lcid)
	{
		RootSite = rootSite;
		ContentDatabase = contentDatabase;
		RetryCount = retryCount;
		Lcid = lcid;
	}

	internal SiteProvisioningContext()
	{
	}

	public virtual void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		if (info != null)
		{
			info.AddValue("provCtxVersion", 4, typeof(byte));
			info.AddValue("retryCount", RetryCount, typeof(int));
			info.AddValue("lcid", Lcid, typeof(int));
			info.AddValue("rootSiteUri", RootSiteUri.OriginalString, typeof(string));
			info.AddValue("owner", Owner, typeof(string));
			info.AddValue("desiredAbsoluteUri", DesiredAbsoluteUri.OriginalString, typeof(string));
			info.AddValue("webTemplate", WebTemplate, typeof(string));
			info.AddValue("managerType", ManagerType, typeof(Type));
			info.AddValue("title", Title, typeof(string));
			info.AddValue("compatibilityLevel", CompatibilityLevel, typeof(int));
			info.AddValue("correlationId", CorrelationId, typeof(Guid));
			info.AddValue("description", Description, typeof(string));
			info.AddValue("ownerEmail", OwnerEmail, typeof(string));
			info.AddValue("ownerName", OwnerName, typeof(string));
			info.AddValue("secondaryOwner", SecondaryOwner, typeof(string));
			info.AddValue("createWithoutSiteMaster", CreateWithoutSiteMaster, typeof(bool));
			info.AddValue("isShareByEmailGuestUser", IsShareByEmailGuestUser, typeof(bool));
		}
	}

	public SiteProvisioningContext(SerializationInfo info, StreamingContext context)
	{
		if (info != null)
		{
			ProvCtxVersion = (byte)info.GetValue("provCtxVersion", typeof(byte));
			RetryCount = (int)info.GetValue("retryCount", typeof(int));
			Lcid = (int)info.GetValue("lcid", typeof(int));
			RootSiteUri = ((ProvCtxVersion == 1) ? ((Uri)info.GetValue("rootSiteUri", typeof(Uri))) : new Uri((string)info.GetValue("rootSiteUri", typeof(string))));
			Owner = (string)info.GetValue("owner", typeof(string));
			DesiredAbsoluteUri = ((ProvCtxVersion == 1) ? ((Uri)info.GetValue("desiredAbsoluteUri", typeof(Uri))) : new Uri((string)info.GetValue("desiredAbsoluteUri", typeof(string))));
			WebTemplate = (string)info.GetValue("webTemplate", typeof(string));
			ManagerType = (Type)info.GetValue("managerType", typeof(Type));
			if (ProvCtxVersion >= 2)
			{
				Title = (string)info.GetValue("title", typeof(string));
				CompatibilityLevel = (int)info.GetValue("compatibilityLevel", typeof(int));
				CorrelationId = (Guid)info.GetValue("correlationId", typeof(Guid));
				Description = (string)info.GetValue("description", typeof(string));
				OwnerEmail = (string)info.GetValue("ownerEmail", typeof(string));
				OwnerName = (string)info.GetValue("ownerName", typeof(string));
				SecondaryOwner = (string)info.GetValue("secondaryOwner", typeof(string));
			}
			if (ProvCtxVersion >= 3)
			{
				CreateWithoutSiteMaster = (bool)info.GetValue("createWithoutSiteMaster", typeof(bool));
			}
			if (ProvCtxVersion >= 4)
			{
				IsShareByEmailGuestUser = (bool)info.GetValue("isShareByEmailGuestUser", typeof(bool));
			}
		}
	}
}
