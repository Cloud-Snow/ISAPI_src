using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Web.Configuration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.Publishing;

public class PackageGeneration : LayoutsPageBase
{
	private const int DATAID_BCSCLIENTOUTLOOKSYNC = 10437;

	private const int DATAID_BCSCLIENTINTEROPSP15O14 = 10439;

	protected override bool AllowAnonymousAccess => true;

	protected override void OnLoad(EventArgs e)
	{
		SPLongOperation sPLongOperation = null;
		try
		{
			if (Page.IsPostBack)
			{
				Version result = null;
				if (base.Request.QueryString["ClientVersion"] != null)
				{
					if (!Version.TryParse(base.Request.QueryString["ClientVersion"], out result))
					{
						throw new ArgumentException(Resources.ResourceManager.GetString("InvalidQueryStringInPackageGeneration"));
					}
					try
					{
						LobiClientUtility.GetOfficeClientInfo(result);
					}
					catch
					{
						throw new ArgumentException(Resources.ResourceManager.GetString("InvalidQueryStringInPackageGeneration"));
					}
				}
				if (base.Request.QueryString["ListId"] == null)
				{
					throw new ArgumentException(Resources.ResourceManager.GetString("InvalidQueryStringInPackageGeneration"));
				}
				Guid guid = new Guid(base.Request.QueryString["ListId"]);
				SPList list = base.Web.Lists.GetList(guid, fetchMetadata: false);
				if (list == null)
				{
					throw new ArgumentException(Resources.ResourceManager.GetString("InvalidQueryStringInPackageGeneration"));
				}
				sPLongOperation = new SPLongOperation(this);
				sPLongOperation.LeadingHTML = Resources.ResourceManager.GetString("PackageGenerationLeadingText");
				sPLongOperation.Begin();
				if (!Publisher.IsEntitySetWithOutlookItemType(list))
				{
					throw new PublishException(Resources.ResourceManager.GetString("PublishingInvalidOutlookItemType"));
				}
				SQM.DpIncrementOne(SQMDP.DATAID_BCSCLIENTOUTLOOKSYNC);
				Publisher publisher = new Publisher(result);
				PackageInfo packageInfo = publisher.PublishSimpleSolution(base.Web.Url, guid, null);
				string url = packageInfo.Url;
				bool isCookieBasedAuthentication = SPSecurity.AuthenticationMode != AuthenticationMode.Windows;
				string scriptLiteralToEncode = Resources.ResourceManager.GetString("InstallClrPromptText");
				string text = "http://go.microsoft.com/fwlink/?LinkId=257792";
				LobiClientInfo officeClientInfo = LobiClientUtility.GetOfficeClientInfo(result);
				if (!LobiClientUtility.IsOfficeClientVersion14(officeClientInfo))
				{
					scriptLiteralToEncode = string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("InstallBcsClientPreRequisitePromptText"), new object[1] { text });
				}
				else
				{
					SQM.DpIncrementOne(SQMDP.DATAID_BCSCLIENTINTEROPSP15O14);
				}
				string strScript = BuildClientScript(SPHttpUtility.EcmaScriptStringLiteralEncode(url.ToLowerInvariant()), isCookieBasedAuthentication, SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetVersionedString15("InstallBcsPromptText")), SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.ResourceManager.GetString("LaunchBcsInstallerErrorText")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.ResourceManager.GetString("CannotInstallOrUpdateExternalListOnClientErrorText")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.ResourceManager.GetString("CannotRunFromInternetZoneErrorText")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.ResourceManager.GetString("ClientCacheNotUpgradedErrorText")));
				sPLongOperation?.EndScript(strScript);
			}
			base.OnLoad(e);
		}
		catch (Exception ex)
		{
			SPUtility.TransferToErrorPage(ex.Message);
		}
		finally
		{
			sPLongOperation?.Dispose();
		}
	}

	private static string BuildClientScript(string publishedUrl, bool isCookieBasedAuthentication, string installBcsMessage, string installClrMessage, string launchBcsError, string cannotInstallNow, string cannotRunFromInternetZone, string cacheNotUpgradedError)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(GetJsStringFromResource());
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "\nLaunchBcs('{0}', {1}, '{2}', '{3}', '{4}','{5}','{6}','{7}');", publishedUrl, isCookieBasedAuthentication.ToString().ToLower(CultureInfo.InvariantCulture), installBcsMessage, installClrMessage, launchBcsError, cannotInstallNow, cannotRunFromInternetZone, cacheNotUpgradedError));
		stringBuilder.Append("\nwindow.history.go(-2);");
		return stringBuilder.ToString();
	}

	private static string GetJsStringFromResource()
	{
		string result = string.Empty;
		Assembly assembly = typeof(PackageGeneration).Assembly;
		Stream manifestResourceStream = assembly.GetManifestResourceStream("Microsoft.Office.SharePoint.ClientExtensions.PackageGeneration.js");
		if (manifestResourceStream != null)
		{
			using StreamReader streamReader = new StreamReader(manifestResourceStream);
			result = streamReader.ReadToEnd();
		}
		else
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Could not find resource 'Microsoft.Office.SharePoint.ClientExtensions.PackageGeneration.js'");
		}
		return result;
	}

	public PackageGeneration()
	{
	}
}
