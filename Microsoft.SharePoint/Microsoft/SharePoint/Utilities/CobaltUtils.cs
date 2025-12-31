using System;
using System.Collections.Generic;
using System.Globalization;
using Cobalt;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Utilities;

internal static class CobaltUtils
{
	public const string AreWeCoauthoringPropertyBagKey = "vti_coauthStatusPropertyBag";

	public static string CachedNewAuthorInSessionPrefix = StsHostMetadataStorePullCommit.CobaltMetadataKeyPrefix + HostMetadataStore.NewInSessionKeyPrefix;

	public static Error MapHResultToCobaltError(uint hresult, string message = null, Request request = null)
	{
		ErrorValue errorValue;
		switch (hresult)
		{
		case 2147942402u:
		case 2164391984u:
			errorValue = ErrorValue.FileNotFound;
			break;
		case 2147942403u:
			errorValue = ErrorValue.PathNotFound;
			break;
		case 2147944216u:
		case 2164392014u:
			errorValue = ErrorValue.QuotaExceeded;
			break;
		case 2147942405u:
		case 2147942612u:
			errorValue = AccessDeniedError(null, request);
			break;
		case 2147942433u:
			errorValue = ErrorValue.FileAlreadyLockedOnServer;
			break;
		case 2147943550u:
		case 2164391957u:
		case 2164391991u:
		case 2164720970u:
			errorValue = ErrorValue.StoreBusyRetryLater;
			break;
		case 2148734208u:
		case 2148734464u:
		case 2148735236u:
		case 2164720145u:
			errorValue = ErrorValue.StoreBusyRetryLater;
			break;
		case 2147942424u:
			errorValue = ErrorValue.FileTooLarge;
			break;
		case 2147942554u:
			errorValue = ErrorValue.MinorVersionLimit;
			break;
		case 2147942606u:
		case 2164392051u:
		case 2164392055u:
		case 553779315u:
			errorValue = ErrorValue.InvalidUrl;
			break;
		case 2164391990u:
			errorValue = ErrorValue.FileAlreadyCheckedOutOnServer;
			break;
		case 2147942558u:
			errorValue = ErrorValue.DocumentCheckoutRequired;
			break;
		case 2147948402u:
		case 2147948409u:
			errorValue = ErrorValue.FileAlreadyLockedOnServer;
			break;
		case 2147746278u:
			errorValue = ErrorValue.BlockedFileType;
			break;
		case 2164392041u:
			errorValue = ErrorValue.MissingRequiredProps;
			break;
		case 2147749974u:
			errorValue = ErrorValue.FileEncrypted;
			break;
		case 2164392133u:
		case 2164392134u:
		case 2164392135u:
			errorValue = ErrorValue.SharePointValidationFailure;
			break;
		case 2164392127u:
			errorValue = ErrorValue.DuplicateValueFound;
			break;
		case 2164392137u:
			errorValue = ErrorValue.InvalidLookupParent;
			break;
		case 2164392073u:
			errorValue = ErrorValue.CanceledByEventHandler;
			break;
		case 2164392120u:
			errorValue = ErrorValue.UnsupportedFileType;
			break;
		case 2164758019u:
		case 2164758020u:
		case 2164758022u:
		case 2164758024u:
		case 2164758025u:
		case 2164758026u:
		case 2164758028u:
		case 2164758029u:
		case 2164758030u:
		case 2164758031u:
		case 2164758032u:
		case 2164758033u:
		case 2164758034u:
		case 2164758035u:
		case 2164758036u:
			errorValue = ErrorValue.KnownVirus;
			break;
		case 2164758021u:
		case 2164758023u:
		case 2164758027u:
			errorValue = ErrorValue.VirusCleaned;
			break;
		case 2147749968u:
		case 2147749969u:
		case 2147749970u:
		case 2147749972u:
		case 2147749973u:
			errorValue = ErrorValue.GenericVirus;
			break;
		case 2164392044u:
		case 2164392045u:
			errorValue = ErrorValue.CanaryError;
			break;
		case 2147943860u:
			errorValue = ErrorValue.LockRequestFail;
			break;
		case 2147942487u:
			errorValue = ErrorValue.InvalidArgument;
			break;
		case 2164392039u:
			errorValue = ErrorValue.FileAlreadyExists;
			break;
		default:
			errorValue = ((!CobaltErrorHresultUtils.IsCobaltHresult((int)hresult)) ? ErrorValue.Unknown : CobaltErrorHresultUtils.GetErrorValueFromCobaltHresult((int)hresult));
			break;
		}
		Error error = new Error(errorValue, message);
		error.ChainedError = new HResultError(hresult, null);
		return error;
	}

	public static Error MapHResultToCobaltError(int hresult, string message = null, Request request = null)
	{
		return MapHResultToCobaltError((uint)hresult, message, request);
	}

	public static ErrorValue AccessDeniedError(SPSite spSite = null, Request request = null)
	{
		if (spSite == null && SPContext.Current != null)
		{
			spSite = SPContext.Current.Site;
		}
		if (spSite != null && spSite.ReadOnly && request != null && request.GenericRoundtripOption.Input.ClientProtocolVersionNumber != null && request.GenericRoundtripOption.Input.ClientProtocolVersionNumber.MajorVersion >= 2 && request.GenericRoundtripOption.Input.ClientProtocolVersionNumber.MinorVersion >= 2)
		{
			return ErrorValue.SiteReadOnlyMode;
		}
		if (SPContext.Current != null)
		{
			SPWeb web = SPContext.Current.Web;
			if (web != null)
			{
				ULS.SendTraceTag(6940508u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Is user a site admin? {0}.", web.UserIsSiteAdmin);
			}
		}
		return ErrorValue.FileUnauthorizedAccess;
	}

	internal static string CachedNewAuthorInSessionKeyForCurrentUser(SPFile spFile)
	{
		try
		{
			StsHostMetadataStorePullCommit stsHostMetadataStorePullCommit = new StsHostMetadataStorePullCommit(spFile, null);
			return StsHostMetadataStorePullCommit.CobaltMetadataKeyPrefix + stsHostMetadataStorePullCommit.CurrentUserNewInSessionKey;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6940509u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "CachedNewAuthorInSessionKeyForCurrentUser failed: {0}", ex);
		}
		return null;
	}

	internal static void UpdateCachedValuesInPropertyBag(bool? areWeCoauthoring, bool? isNewAuthorInSession, List<object> toRemove, SPFile spFile, string lockId)
	{
		if (spFile == null || !spFile.Exists)
		{
			return;
		}
		List<Tuple<object, object>> list = new List<Tuple<object, object>>();
		if (toRemove == null)
		{
			toRemove = new List<object>();
		}
		if (areWeCoauthoring.HasValue)
		{
			if (areWeCoauthoring.Value)
			{
				if (spFile.Properties["vti_coauthStatusPropertyBag"] == null)
				{
					list.Add(new Tuple<object, object>("vti_coauthStatusPropertyBag", "true"));
				}
			}
			else if (spFile.Properties["vti_coauthStatusPropertyBag"] != null)
			{
				toRemove.Add("vti_coauthStatusPropertyBag");
			}
		}
		if (isNewAuthorInSession.HasValue)
		{
			string text = CachedNewAuthorInSessionKeyForCurrentUser(spFile);
			if (text != null)
			{
				if (isNewAuthorInSession.Value)
				{
					if (spFile.Properties[text] == null)
					{
						list.Add(new Tuple<object, object>(text, "true"));
					}
				}
				else if (spFile.Properties[text] != null)
				{
					toRemove.Add(text);
				}
			}
		}
		if (list.Count > 0 || toRemove.Count > 0)
		{
			UpdatePropertyBag(spFile, lockId, list, toRemove);
		}
	}

	private static void UpdatePropertyBag(SPFile spFile, string lockId, IEnumerable<Tuple<object, object>> argsToAdd, IEnumerable<object> argsToRemove)
	{
		try
		{
			foreach (object item in argsToRemove)
			{
				spFile.Properties.Remove(item);
			}
			foreach (Tuple<object, object> item2 in argsToAdd)
			{
				spFile.Properties[item2.Item1] = item2.Item2;
			}
			spFile.UpdateInternal(migrationSemantics: false, reGhost: true, lockId);
		}
		catch (SPException ex)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "SpErrorCode:{0}\n{1}", new object[2]
			{
				ex.ErrorCode.ToString("x", CultureInfo.InvariantCulture),
				ex.ToString()
			});
			ULS.SendTraceTag(6940510u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "UpdatePropertyBag Threw SPException {0}\n{1}}", text, ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6940511u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "UpdatePropertyBag Threw {0}", ex2);
		}
	}
}
