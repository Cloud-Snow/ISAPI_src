using System;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.Claims;

public static class ClaimProvidersInstaller
{
	public static void Install()
	{
		SPClaimProviderDefinition sPClaimProviderDefinition = new SPClaimProviderDefinition(SPResource.GetString("FederatedDirectoryClaimProviderDisplayName"), SPResource.GetString("FederatedDirectoryClaimProviderDisplayName"), typeof(FederatedDirectoryClaimProvider).Assembly.FullName, typeof(FederatedDirectoryClaimProvider).FullName);
		sPClaimProviderDefinition.IsEnabled = true;
		sPClaimProviderDefinition.IsUsedByDefault = true;
		SPClaimProviderManager local = SPClaimProviderManager.Local;
		if (local.DoesClaimProviderExist(sPClaimProviderDefinition.ClaimProvider.Name))
		{
			ULS.SendTraceTag(4548187u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "FederatedDirectoryClaimProvider already exists on farm. InternalName: {0}", sPClaimProviderDefinition.ClaimProvider.Name);
		}
		else
		{
			ULS.SendTraceTag(4548188u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Installing FederatedDirectoryClaimProvider on farm. InternalName: {0}", sPClaimProviderDefinition.ClaimProvider.Name);
			try
			{
				local.AddClaimProvider(sPClaimProviderDefinition);
				local.Update();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4548189u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "SPClaimProviderManager threw an exception when adding FederatedDirectoryClaimProvider. Exception: {0}", ex.ToString());
			}
		}
		if (!local.DoesClaimProviderExist(sPClaimProviderDefinition.ClaimProvider.Name))
		{
			string text = string.Format(CultureInfo.InvariantCulture, "Claim provider install failed. DisplayName: '{0}' InternalName: '{1}'", new object[2]
			{
				sPClaimProviderDefinition.DisplayName,
				sPClaimProviderDefinition.ClaimProvider.Name
			});
			ULS.SendTraceTag(4548190u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, text);
			throw new InvalidOperationException(text);
		}
	}
}
