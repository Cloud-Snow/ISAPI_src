using System.Globalization;
using System.Reflection;
using Microsoft.Office.Web.Common.RequestPipe;
using Microsoft.Office.Web.Conversion.ViewerInterface;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Word.Server;

internal static class ResourceHelper
{
	private static Assembly s_intlAssembly = Assembly.Load("Microsoft.Office.Word.Server.intl, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c");

	private static SPResourceManager s_resourceManager = new SPResourceManager("Microsoft.Office.Word.Server.intl", s_intlAssembly);

	internal static string GetString(LocStringId locStringId)
	{
		return GetStringCore(locStringId, CultureInfo.CurrentUICulture);
	}

	internal static string GetStringCore(LocStringId locStringId, CultureInfo cultureInfo)
	{
		return s_resourceManager.GetString(locStringId.ToString(), cultureInfo);
	}

	internal static string FormatString(LocStringId locStringId, params object[] args)
	{
		return FormatStringCore(locStringId, CultureInfo.CurrentUICulture, args);
	}

	internal static string FormatStringCore(LocStringId locStringId, CultureInfo cultureInfo, params object[] args)
	{
		return string.Format(cultureInfo, GetStringCore(locStringId, cultureInfo), args);
	}

	private static LocStringId GetLocStringIdFromOurResult(Result result)
	{
		switch (result)
		{
		case Result.FileNotFoundInSharepointLibrary:
			return LocStringId.SharepointFileNotFoundError;
		case Result.InsufficientPermissionsOnDownload:
			return LocStringId.ChangedPermissionsDocLibDLError;
		case Result.UserTokenExpiredBeforeDownload:
			return LocStringId.ExpiredUserTokenDLError;
		case Result.InsufficientPermissionsOnUpload:
			return LocStringId.ChangedPermissionsDocLibULError;
		case Result.UserTokenExpiredBeforeUpload:
			return LocStringId.ExpiredUserTokenULError;
		case Result.InputFileCouldNotBeDownloaded:
			return LocStringId.UnknownDocLibDLError;
		case Result.ConvertedFileCouldNotBeUploaded:
		case Result.OutputFileReadOnly:
			return LocStringId.UnknownDocLibULError;
		case Result.ItemNotAssignedToWorker:
			return LocStringId.UnknownWordServicesError;
		case Result.ItemAssignedWorkerDied:
			return LocStringId.UnknownWordServicesError;
		case Result.ItemExceededMaxConversionTime:
			return LocStringId.UnknownWordServicesError;
		case Result.SyncConversionNotAllowed:
			return LocStringId.SyncConversionNotAllowedError;
		case Result.ItemExceededMaxSyncConversion:
			return LocStringId.ItemExceededMaxSyncConversionError;
		case Result.UnknownFailure:
			return LocStringId.UnknownWordServicesError;
		default:
			return LocStringId.UnknownWordServicesError;
		}
	}

	private static LocStringId GetLocStringIdFromFrameworkResult(ConversionResult conversionResult)
	{
		return conversionResult switch
		{
			ConversionResult.WorkerException => LocStringId.AppWorkerExceptionError, 
			ConversionResult.WorkerHung => LocStringId.AppWorkerHungError, 
			ConversionResult.WorkerCrashed => LocStringId.AppWorkerCrashedError, 
			_ => LocStringId.UnknownFrameworkError, 
		};
	}

	private static LocStringId GetLocStringIdFromServerResultCode(ServerResultCode serverResult)
	{
		return serverResult switch
		{
			ServerResultCode.UnexpectedError => LocStringId.GenericConversionError, 
			ServerResultCode.InvalidParameter => LocStringId.UnknownWordServicesError, 
			ServerResultCode.CantOpenDocument => LocStringId.GenericConversionError, 
			ServerResultCode.CantCreateDocument => LocStringId.GenericConversionError, 
			ServerResultCode.InvalidCurrentDocument => LocStringId.UnknownWordServicesError, 
			ServerResultCode.DocumentAlreadyOpen => LocStringId.UnknownWordServicesError, 
			ServerResultCode.ApplicationServerError => LocStringId.GenericConversionError, 
			ServerResultCode.DocumentIsIRMProtected => LocStringId.IrmProtectionError, 
			ServerResultCode.DocumentIsEncrypted => LocStringId.EncryptedError, 
			ServerResultCode.FileTypeBlocked => LocStringId.FileTypeBlockedError, 
			ServerResultCode.FileTypeUnsupported => LocStringId.FileTypeUnsupportedError, 
			ServerResultCode.ThirdPartyPDFRendererFailed => LocStringId.ThirdPartyPDFConverterError, 
			ServerResultCode.ThirdPartyXPSRendererFailed => LocStringId.ThirdPartyXPSConverterError, 
			ServerResultCode.DocumentRejectedByGatekeeper => LocStringId.GatekeeperFailedError, 
			ServerResultCode.DocumentHasOCX => LocStringId.DocumentHasOCXError, 
			_ => LocStringId.UnknownWordServicesError, 
		};
	}

	internal static LocStringId GetLocStringIdFromResult(Result result)
	{
		if (result < (Result)65536)
		{
			return GetLocStringIdFromOurResult(result);
		}
		if (result < (Result)131072)
		{
			return GetLocStringIdFromFrameworkResult((ConversionResult)result);
		}
		ServerResultCode serverResultCode = ConversionResultHelper.GetServerResultCode((ConversionResult)result);
		return GetLocStringIdFromServerResultCode(serverResultCode);
	}
}
