using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Web;
using Microsoft.Office.OpenWebApplication;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Internal;

namespace Microsoft.SharePoint.Utilities;

[ClientCallableType(ServerTypeId = "D695593A-D289-4151-9C0F-5AA5C350E98A", Name = "WopiHostUtility")]
public static class SPWOPIHostUtility
{
	internal const string YammerEnabledSessionContextName = "YammerEnabled";

	private const string YammerAppPrincipalId = "00000005-0000-0FF1-CE00-000000000000";

	private const string ExchangeAppPrincipalId = "00000002-0000-0FF1-CE00-000000000000";

	private const string TeamspaceAppPrincipalId = "6B4B7FB3-0CD3-406A-85D0-4E4DBB1C4A66";

	private const uint maxExecutionTimeForGetWOPITargetProperties = 200u;

	private const int maxRoundTripsForGetWOPITargetProperties = 5;

	private static readonly HashSet<string> yammerDisabledExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".ONE", ".ONETOC2", ".ONETOC" };

	private static Dictionary<SPWOPIFrameAction, SPWOPIAction> _actionFrameToActionMap = LoadActionFrameToActionMap();

	private static Dictionary<SPWOPIFrameAction, SPWOPIAction> LoadActionFrameToActionMap()
	{
		Dictionary<SPWOPIFrameAction, SPWOPIAction> dictionary = new Dictionary<SPWOPIFrameAction, SPWOPIAction>();
		dictionary[SPWOPIFrameAction.View] = SPWOPIAction.View;
		dictionary[SPWOPIFrameAction.Edit] = SPWOPIAction.Edit;
		dictionary[SPWOPIFrameAction.MobileView] = SPWOPIAction.MobileView;
		dictionary[SPWOPIFrameAction.InteractivePreview] = SPWOPIAction.InteractivePreview;
		dictionary[SPWOPIFrameAction.Syndicate] = SPWOPIAction.Syndicate;
		dictionary[SPWOPIFrameAction.LegacyWebService] = SPWOPIAction.LegacyWebService;
		return dictionary;
	}

	internal static void AppendToSessionContext(WopiUrlData wopiData, string name, string value)
	{
		string sessionContext = wopiData.SessionContext;
		wopiData.SessionContext = sessionContext + (string.IsNullOrEmpty(sessionContext) ? string.Empty : "&") + name + "=" + value;
	}

	internal static SPWOPIProperties GetWOPITargetPropertiesWithOptionalValidation(string fileUrl, SPWOPIFrameAction requestedAction, bool validateCaller = true)
	{
		SPWOPIProperties sPWOPIProperties = null;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GetWopiTargetProperties))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetWopiTargetProperties", TaggingUtilities.ReserveTag(8945669u), TaggingUtilities.ReserveTag(8945670u), TaggingUtilities.ReserveTag(8945671u));
			string appIdentifier = null;
			if (validateCaller)
			{
				if (SPContext.Current != null && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU30))
				{
					ValidateCaller(sPReliabilityMonitor, out appIdentifier);
				}
				else
				{
					string text = ValidateCallerObsolete();
					if (!string.IsNullOrEmpty(text))
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8945672u), "failed caller validation");
						throw new UnauthorizedAccessException(text);
					}
				}
			}
			SPWeb web = null;
			try
			{
				using (new SPMonitoredScope("GetWOPITargetProperties", 200u, new SPSqlQueryCounter(5)))
				{
					HttpContext current = HttpContext.Current;
					if (!SPWOPIHost.GetWopiTarget(current, out web, out var fileOrFolderObject, out var spSettings, fileUrl))
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8945673u), "Could not obtain the WOPI target itself");
						throw new SPException(string.Format(CultureInfo.InvariantCulture, "Failed to obtain the WOPI target info for file : '{0}'.", new object[1] { fileUrl }));
					}
					if (SPContext.Current != null && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU30))
					{
						AuditCaller(fileOrFolderObject, appIdentifier);
					}
					SPWOPIAction value = SPWOPIAction.Default;
					if (!_actionFrameToActionMap.TryGetValue(requestedAction, out value))
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8945674u), "The requested action is unknown");
						throw new SPException(string.Format(CultureInfo.InvariantCulture, "Unknown requested action for file : '{0}'.", new object[1] { fileUrl }));
					}
					if (web != null && fileOrFolderObject != null)
					{
						try
						{
							sPWOPIProperties = GetWOPITargetProperties(current, web, fileOrFolderObject, value, spSettings, string.Empty);
						}
						catch (Exception ex)
						{
							sPReliabilityMonitor.UnexpectedFailure(ex);
							throw new SPException(string.Format(CultureInfo.InvariantCulture, "Unexpected exception for file '{0}'. This file type is currently not supported by WAC.", new object[1] { fileUrl }));
						}
						if (sPWOPIProperties == null)
						{
							sPReliabilityMonitor.UnexpectedFailure("WOPI call completed, but with no result.");
							throw new SPException(string.Format(CultureInfo.InvariantCulture, "Unable to obtain WOPI target info for '{0}'. This file type is currently not supported by WAC.", new object[1] { fileUrl }));
						}
						if (!string.IsNullOrEmpty(sPWOPIProperties.ErrorMessageToDisplay))
						{
							ULS.SendTraceTag(8945675u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "WOPI infrastructure encountered a known error: " + sPWOPIProperties.ErrorMessageToDisplay);
							sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8945676u), "The WOPI infrastructure encountered a known error. See above trace for the actual error");
							throw new SPException(sPWOPIProperties.ErrorMessageToDisplay);
						}
					}
				}
			}
			finally
			{
				if (web != null)
				{
					web.Close();
					web = null;
				}
			}
			sPReliabilityMonitor.Success();
		}
		return sPWOPIProperties;
	}

	[ClientCallableMethod(OperationType = OperationType.Read, Name = "GetWopiTargetPropertiesByUrl")]
	public static SPWOPIProperties GetWOPITargetPropertiesByUrl(string fileUrl, SPWOPIFrameAction requestedAction)
	{
		return GetWOPITargetPropertiesWithOptionalValidation(fileUrl, requestedAction);
	}

	private static string ValidateCallerObsolete()
	{
		string result = string.Empty;
		if (SPAppRequestContext.Current == null)
		{
			result = "The app context is null. This API can only be called from apps.";
		}
		if (!SPUtility.IsAppWithFullControl())
		{
			result = "This API can only be called from apps having full control permission.";
		}
		SPAppPrincipal appPrincipal = SPAppRequestContext.Current.GetAppPrincipal(SPServiceContext.Current);
		if (appPrincipal == null)
		{
			result = "Null principal in app context.";
		}
		string appPrincipalFromAppId = GetAppPrincipalFromAppId(appPrincipal.NameIdentifier);
		if (string.IsNullOrEmpty(appPrincipalFromAppId) || (string.Compare(appPrincipalFromAppId.ToUpperInvariant(), "00000005-0000-0FF1-CE00-000000000000", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(appPrincipalFromAppId.ToUpperInvariant(), "00000002-0000-0FF1-CE00-000000000000", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(appPrincipalFromAppId.ToUpperInvariant(), "6B4B7FB3-0CD3-406A-85D0-4E4DBB1C4A66", StringComparison.OrdinalIgnoreCase) != 0))
		{
			result = "The app does not have permissions to call this API: " + appPrincipalFromAppId;
		}
		return result;
	}

	private static void ValidateCaller(SPReliabilityMonitor monitor, out string appIdentifier)
	{
		appIdentifier = string.Empty;
		string text = string.Empty;
		SPAppPrincipal sPAppPrincipal = null;
		if (string.IsNullOrEmpty(text) && SPAppRequestContext.Current == null)
		{
			text = "The app context is null. This API can only be called from apps.";
		}
		if (string.IsNullOrEmpty(text) && !SPUtility.IsAppWithFullControl())
		{
			text = "This API can only be called from apps having full control permission.";
		}
		if (string.IsNullOrEmpty(text))
		{
			sPAppPrincipal = SPAppRequestContext.Current.GetAppPrincipal(SPServiceContext.Current);
			if (sPAppPrincipal == null)
			{
				text = "Null principal in app context.";
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			appIdentifier = GetAppPrincipalFromAppId(sPAppPrincipal.NameIdentifier);
			if (string.IsNullOrEmpty(appIdentifier) || (SPGlobal.IsSPO && string.Compare(appIdentifier.ToUpperInvariant(), "00000002-0000-0FF1-CE00-000000000000", StringComparison.OrdinalIgnoreCase) != 0 && (SPKillSwitch.IsActivated(new Guid("80e738da-4cd9-4e14-908d-642c780fc7d7"), "11/5/2015", "OCW_GetWopiTargetPropertiesByUrl") || string.Compare(appIdentifier.ToUpperInvariant(), "2d4d3d8e-2be3-4bef-9f87-7875a61c29de", StringComparison.OrdinalIgnoreCase) != 0)))
			{
				text = "The app does not have permissions to call this API: " + appIdentifier;
			}
		}
		if (string.IsNullOrEmpty(text))
		{
			if (string.IsNullOrEmpty(appIdentifier))
			{
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(17053121u), "failed caller validation");
				throw new UnauthorizedAccessException("Unknown app identifier.");
			}
			return;
		}
		monitor.ExpectedFailure(TaggingUtilities.ReserveTag(17053122u), "failed caller validation");
		throw new UnauthorizedAccessException(text);
	}

	private static void AuditCaller(object fileOrFolderObject, string appIdentifier)
	{
		SPFile sPFile = fileOrFolderObject as SPFile;
		SPFolder folder = fileOrFolderObject as SPFolder;
		string auditString = "App [" + appIdentifier + "] requested WAC token.";
		if (sPFile != null)
		{
			AuditOpen(sPFile, auditString);
		}
		else
		{
			AuditOpen(folder, auditString);
		}
	}

	private static string GetAppPrincipalFromAppId(string appIdentifier)
	{
		if (string.IsNullOrEmpty(appIdentifier))
		{
			return string.Empty;
		}
		string[] array = appIdentifier.Split(new char[1] { '@' }, StringSplitOptions.None);
		if (array.Length > 0)
		{
			return array[0].Trim();
		}
		return string.Empty;
	}

	public static SPWOPIProperties GetWOPITargetProperties(HttpContext httpContext, SPWeb web, object fileOrFolder, SPWOPIAction requestedAction, SPRegionalSettings spSettings, string restriction)
	{
		if (SPWOPIHost.GetWOPITargetInternal(httpContext, web, ref fileOrFolder, ref requestedAction, spSettings, restriction, out var wopiAppUrl, out var wopiFavIconUrl, out var wopiAccessToken, out var wopiAccessTokenTtl, out var errorMessageToDisplay, out var redirectUrl))
		{
			SPWOPIProperties sPWOPIProperties = new SPWOPIProperties();
			sPWOPIProperties.AccessToken = wopiAccessToken;
			sPWOPIProperties.AccessTokenTtl = wopiAccessTokenTtl;
			sPWOPIProperties.WebApplicationUrl = wopiAppUrl;
			sPWOPIProperties.RedirectUrl = redirectUrl;
			sPWOPIProperties.ErrorMessageToDisplay = errorMessageToDisplay;
			sPWOPIProperties.AppIconUrl = wopiFavIconUrl;
			ULS.SendTraceTag(3761863u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "GetWopiTargetProperties: Success");
			return sPWOPIProperties;
		}
		ULS.SendTraceTag(3761864u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "GetWopiTargetProperties: Failed to get WOPI target. Error message: '{0}", errorMessageToDisplay);
		return null;
	}

	internal static bool IsWOPIMessagingEnabled()
	{
		return SPUtility.IsCompatibilityLevel15Up;
	}

	internal static bool IsYammerPanelSupported(SPFile file)
	{
		if (file != null)
		{
			return !yammerDisabledExtensions.Contains(Path.GetExtension(file.Url));
		}
		return false;
	}

	internal static bool IsYammerPanelEnabled(SPWOPIAction action, bool xMessaging = false)
	{
		if ((action == SPWOPIAction.View || action == SPWOPIAction.Edit || action == SPWOPIAction.EditNew) && IsWOPIMessagingEnabled() && YammerSwitch.IsEnabled)
		{
			if (!xMessaging || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.YammerPanelWOPI2))
			{
				if (!xMessaging)
				{
					return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.YammerPanelWOPI);
				}
				return false;
			}
			return true;
		}
		return false;
	}

	internal static void AuditOpen(SPListItem listItem, string brandString)
	{
		if (listItem == null)
		{
			throw new ArgumentException("AuditOpen: Invalid List Item");
		}
		SPFile file = listItem.File;
		SPFolder sPFolder = ((file != null) ? null : listItem.Folder);
		if ((file != null || sPFolder != null) && (file == null || (file.EffectiveAuditMask & SPAuditMaskType.View) != SPAuditMaskType.None) && (sPFolder == null || (sPFolder.EffectiveAuditMask & SPAuditMaskType.View) != SPAuditMaskType.None))
		{
			string empty = string.Empty;
			if (listItem.Audit != null)
			{
				listItem.Audit.WriteAuditEvent(SPAuditEventType.View, brandString, empty);
			}
			else if (listItem.Web.Audit != null)
			{
				listItem.Web.Audit.WriteAuditEvent(SPAuditEventType.View, brandString, empty);
			}
		}
	}

	internal static void AuditOpen(SPFile file, string auditString)
	{
		SPFile.WriteFileActivityLog(file, "WACTokenShared", file.Url, null, auditString);
	}

	internal static void AuditOpen(SPFolder folder, string auditString)
	{
		SPFile.WriteFolderActivityLog(folder, "WACTokenShared", null, auditString);
	}
}
