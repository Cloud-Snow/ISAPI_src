using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Security;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ProfileStoreClaimProviderFeatureReceiver : SPClaimProviderFeatureReceiver
{
	public override string ClaimProviderAssembly => typeof(UserProfileClaimProvider).Assembly.FullName;

	public override string ClaimProviderType => typeof(UserProfileClaimProvider).FullName;

	public override string ClaimProviderDisplayName => StringResourceManager.GetString(LocStringId.UserProfileClaimProviderDisplayName);

	public override string ClaimProviderDescription => StringResourceManager.GetString(LocStringId.UserProfileClaimProviderDisplayName);

	private void ExecuteBaseFeatureActivated(SPFeatureReceiverProperties properties)
	{
		base.FeatureActivated(properties);
		SPIdentityClaimMapperManager mapperManager = GetMapperManager();
		try
		{
			mapperManager.Mapper = GetUserProfileIdentityClaimMapper();
			mapperManager.Update();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1156226u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error registering Identity Claim Mapper, exception: {0}.", ex);
			throw;
		}
	}

	private static SPIdentityClaimMapperManager GetMapperManager()
	{
		SPIdentityClaimMapperManager local = SPIdentityClaimMapperManager.Local;
		if (null == local)
		{
			ULS.SendTraceTag(1156227u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SPIdentityClaimMapperManager not provisioned.");
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.IdentityClaimMapperManagerNotProvisioned));
		}
		return local;
	}

	private static SPIdentityClaimMapper GetUserProfileIdentityClaimMapper()
	{
		return new UserProfileIdentityClaimMapper();
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		TryBlock tryBlock = delegate
		{
			ExecuteBaseFeatureActivated(properties);
		};
		string activationFailure = "User Profile claims provider feature couldn't be activated.";
		CatchBlock catchBlock = delegate(Exception e)
		{
			object[] data2 = new object[2] { activationFailure, e.Message };
			ULS.SendTraceTag(1156230u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0} Exception '{1}' has occured", data2);
		};
		ULS.SendWatsonOnExceptionTag(1156231u, ULSCat.msoulscat_SPS_UserProfiles, activationFailure, fRethrowException: true, tryBlock, catchBlock, null);
		string text = "User Profile claims provider feature  is activated.";
		object[] data = new object[1] { text };
		ULS.SendTraceTag(1156232u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "{0}", data);
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		string text = "User Profile claims provider feature is deactivated now .";
		object[] data = new object[1] { text };
		ULS.SendTraceTag(1156233u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "{0}", data);
		base.FeatureDeactivating(properties);
		SPIdentityClaimMapperManager mapperManager = GetMapperManager();
		try
		{
			SPIdentityClaimMapper mapper = mapperManager.Mapper;
			if (mapper is UserProfileIdentityClaimMapper)
			{
				mapperManager.Mapper = null;
				mapperManager.Update();
				ULS.SendTraceTag(1156234u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "The UserProfileIdentityClaimMapper has been deactivated.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1156235u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error deactivating Identity Claim Mapper, exception: {0}.", ex);
			throw;
		}
	}
}
