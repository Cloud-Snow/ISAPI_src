using System;
using System.Globalization;
using System.Management.Automation;
using System.Net;
using System.Security.Permissions;
using System.Web.Services.Protocols;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.Xml;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("New", "SPContentDeploymentPath", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletNewContentDeploymentPath : SPNewCmdletBase<ContentDeploymentPath>
{
	internal const string AuthenticationTypeWindows = "NTLM";

	internal const string AuthenticationTypeBasic = "Basic";

	internal const string RootSiteUrl = "/";

	private Uri sourceWebApplicationUri;

	private string sourceSiteUrl;

	private string authenticationType;

	private string pathUserId;

	private string pathPassWord;

	private string destinationSiteUrl;

	[Parameter(Mandatory = true)]
	public string Name
	{
		get
		{
			return GetProp<string>("Name");
		}
		set
		{
			SetProp("Name", value);
		}
	}

	[Parameter(Mandatory = false)]
	public string Description
	{
		get
		{
			return GetProp<string>("Description");
		}
		set
		{
			SetProp("Description", value);
		}
	}

	[Parameter(Mandatory = true)]
	public SPWebApplicationPipeBind SourceSPWebApplication
	{
		get
		{
			return GetProp<SPWebApplicationPipeBind>("SourceSPWebApplication");
		}
		set
		{
			SetProp("SourceSPWebApplication", value);
		}
	}

	[Parameter(Mandatory = true)]
	public SPSitePipeBind SourceSPSite
	{
		get
		{
			return GetProp<SPSitePipeBind>("SourceSPSite");
		}
		set
		{
			SetProp("SourceSPSite", value);
		}
	}

	[Parameter(Mandatory = true)]
	public Uri DestinationCentralAdministrationURL
	{
		get
		{
			return GetProp<Uri>("DestinationCentralAdministrationURL");
		}
		set
		{
			SetProp("DestinationCentralAdministrationURL", value);
		}
	}

	[Parameter(Mandatory = true)]
	public Uri DestinationSPWebApplication
	{
		get
		{
			return GetProp<Uri>("DestinationSPWebApplication");
		}
		set
		{
			SetProp("DestinationSPWebApplication", value);
		}
	}

	[Parameter(Mandatory = true)]
	public string DestinationSPSite
	{
		get
		{
			return GetProp<string>("DestinationSPSite");
		}
		set
		{
			SetProp("DestinationSPSite", value);
		}
	}

	[Parameter(Mandatory = false)]
	public PathAuthenticationOption Authentication
	{
		get
		{
			return GetPropV<PathAuthenticationOption>("Authentication");
		}
		set
		{
			SetProp("Authentication", value);
		}
	}

	[Parameter(Mandatory = true)]
	public PSCredential PathAccount
	{
		get
		{
			return GetProp<PSCredential>("PathAccount");
		}
		set
		{
			SetProp("PathAccount", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter DeployUserNamesEnabled
	{
		get
		{
			return GetSwitch("DeployUserNamesEnabled");
		}
		set
		{
			SetProp("DeployUserNamesEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SPIncludeSecurity DeploySecurityInformation
	{
		get
		{
			return GetPropV<SPIncludeSecurity>("DeploySecurityInformation");
		}
		set
		{
			SetProp("DeploySecurityInformation", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter EventReceiversEnabled
	{
		get
		{
			return GetSwitch("EventReceiversEnabled");
		}
		set
		{
			SetProp("EventReceiversEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter CompressionEnabled
	{
		get
		{
			return GetSwitch("CompressionEnabled");
		}
		set
		{
			SetProp("CompressionEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter PathEnabled
	{
		get
		{
			return GetSwitch("PathEnabled");
		}
		set
		{
			SetProp("PathEnabled", value);
		}
	}

	[Parameter(Mandatory = false)]
	public TemporaryFilesOption KeepTemporaryFilesOptions
	{
		get
		{
			return GetPropV<TemporaryFilesOption>("KeepTemporaryFilesOptions");
		}
		set
		{
			SetProp("KeepTemporaryFilesOptions", value);
		}
	}

	protected override void InternalValidate()
	{
		base.InternalValidate();
		validateSource();
		validateAuthentication();
		validateDestination();
	}

	private void validateSource()
	{
		CommonUtilities.ConfirmNotNull(SourceSPWebApplication, "SourceSPWebApplication");
		SPWebApplication sPWebApplication = null;
		string empty = string.Empty;
		sPWebApplication = SourceSPWebApplication.Read();
		if (sPWebApplication == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.GetString("CmdletParameterSourceSPWebApplicationErrorMessage"), new object[1] { string.Empty }));
		}
		sourceWebApplicationUri = sPWebApplication.GetResponseUri(SPUrlZone.Default);
		empty = sourceWebApplicationUri.ToString();
		CommonUtilities.ConfirmNotNull(SourceSPSite, "SourceSPSite");
		SPSite sPSite = null;
		sPSite = SourceSPSite.Read();
		if (sPSite == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.GetString("CmdletParameterSourceSPSiteErrorMessage"), new object[2]
			{
				string.Empty,
				empty
			}));
		}
		if (sPSite.HostHeaderIsSiteName)
		{
			sourceSiteUrl = sPSite.Url;
		}
		else
		{
			sourceSiteUrl = sPSite.ServerRelativeUrl;
		}
		if (sPSite.WebApplication == null || !sPSite.WebApplication.Id.Equals(sPWebApplication.Id))
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.GetString("CmdletParameterSourceSPSiteErrorMessage"), new object[2] { sourceSiteUrl, empty }));
		}
	}

	private void validateAuthentication()
	{
		authenticationType = "NTLM";
		pathUserId = null;
		pathPassWord = null;
		if (base.Fields.Contains("Authentication"))
		{
			if (Authentication != PathAuthenticationOption.Basic && Authentication != PathAuthenticationOption.Windows)
			{
				throw new ArgumentException(Resources.GetString("CmdletParameterAuthenticationErrorMessage"));
			}
			if (Authentication == PathAuthenticationOption.Basic)
			{
				authenticationType = "Basic";
			}
		}
		CommonUtilities.ConfirmNotNull(PathAccount, "PathAccount");
		pathUserId = PathAccount.UserName;
		pathPassWord = SPSecureString.ToString(PathAccount.Password);
	}

	private void validateDestination()
	{
		CommonUtilities.ConfirmNotNull(DestinationCentralAdministrationURL, "DestinationCentralAdministrationURL");
		string text = DestinationCentralAdministrationURL.ToString();
		ICredentials credentialCache = ContentDeploymentPath.GetCredentialCache(text, pathUserId, pathPassWord, authenticationType);
		try
		{
			VirtualServerInformation[] virtualServersInformation = ContentDeploymentPath.GetVirtualServersInformation(text, credentialCache);
			CommonUtilities.ConfirmNotNull(DestinationSPWebApplication, "DestinationSPWebApplication");
			bool flag = false;
			string text2 = CommonUtilities.EnsureEndsWithPathSeparator(DestinationSPWebApplication.ToString());
			VirtualServerInformation[] array = virtualServersInformation;
			foreach (VirtualServerInformation virtualServerInformation in array)
			{
				if (string.Compare(text2, CommonUtilities.EnsureEndsWithPathSeparator(virtualServerInformation.VirtualServerUrl), StringComparison.OrdinalIgnoreCase) == 0)
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.GetString("CmdletParameterDestinationSPWebApplicationErrorMessage"), new object[1] { text2 }));
			}
			string[] siteCollectionNames = ContentDeploymentPath.GetSiteCollectionNames(text2, text, credentialCache);
			CommonUtilities.ConfirmNotNull(DestinationSPSite, "DestinationSPSite");
			bool flag2 = false;
			destinationSiteUrl = CommonUtilities.EnsureEndsWithPathSeparator(DestinationSPSite);
			if (destinationSiteUrl.StartsWith(text2, StringComparison.OrdinalIgnoreCase))
			{
				destinationSiteUrl = destinationSiteUrl.Substring(checked(text2.Length - 1));
			}
			destinationSiteUrl = CommonUtilities.EnsureUrlStartsAndEndsWithSlash(destinationSiteUrl);
			string[] array2 = siteCollectionNames;
			foreach (string text3 in array2)
			{
				if (string.Compare(destinationSiteUrl, CommonUtilities.EnsureUrlStartsAndEndsWithSlash(text3), StringComparison.OrdinalIgnoreCase) == 0)
				{
					flag2 = true;
					destinationSiteUrl = (string.IsNullOrEmpty(text3) ? "/" : text3);
					break;
				}
			}
			if (!flag2)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.GetString("CmdletParameterDestinationSPSiteErrorMessage"), new object[2] { DestinationSPSite, text2 }));
			}
		}
		catch (WebException ex)
		{
			throw new ArgumentException(ex.Message);
		}
		catch (SoapException ex2)
		{
			throw new ArgumentException(ex2.Message);
		}
	}

	protected override ContentDeploymentPath CreateDataObject()
	{
		ContentDeploymentPath contentDeploymentPath = null;
		ContentDeploymentPathCollection allPaths = ContentDeploymentPath.GetAllPaths();
		contentDeploymentPath = allPaths.Add();
		updateDataObject(contentDeploymentPath);
		return contentDeploymentPath;
	}

	private void updateDataObject(ContentDeploymentPath path)
	{
		if (Name != null)
		{
			path.Name = Name;
		}
		if (Description != null)
		{
			path.Description = Description;
		}
		path.IncludeSecurity = SPIncludeSecurity.All;
		if (base.Fields.Contains("DeploySecurityInformation"))
		{
			path.IncludeSecurity = DeploySecurityInformation;
		}
		path.KeepTemporaryFiles = TemporaryFilesOption.Never;
		if (base.Fields.Contains("KeepTemporaryFilesOptions"))
		{
			path.KeepTemporaryFiles = KeepTemporaryFilesOptions;
		}
		updateBooleanParameter(path);
		updateAuthentication(path);
		updateSource(path);
		updateDestination(path);
		try
		{
			path.Update();
		}
		catch (SPException exception)
		{
			WriteError(exception, ErrorCategory.InvalidOperation, path);
			SkipProcessCurrentRecord();
		}
	}

	private void updateBooleanParameter(ContentDeploymentPath path)
	{
		path.IncludeUserInfoDateTime = SPImportUserInfoDateTimeOption.ImportAll;
		if (base.Fields.Contains("DeployUserNamesEnabled") && !DeployUserNamesEnabled.IsPresent)
		{
			path.IncludeUserInfoDateTime = SPImportUserInfoDateTimeOption.ReplaceUserWithSystemAccount;
		}
		path.EnableEventReceivers = true;
		if (base.Fields.Contains("EventReceiversEnabled"))
		{
			path.EnableEventReceivers = EventReceiversEnabled.IsPresent;
		}
		path.EnableCompression = true;
		if (base.Fields.Contains("CompressionEnabled"))
		{
			path.EnableCompression = CompressionEnabled.IsPresent;
		}
		path.IsPathEnabled = true;
		if (base.Fields.Contains("PathEnabled"))
		{
			path.IsPathEnabled = PathEnabled.IsPresent;
		}
	}

	private void updateAuthentication(ContentDeploymentPath path)
	{
		path.AuthenticationType = authenticationType;
		path.UserId = pathUserId;
		path.Password = pathPassWord;
	}

	private void updateSource(ContentDeploymentPath path)
	{
		path.SourceServerUri = sourceWebApplicationUri;
		path.SourceSiteCollection = sourceSiteUrl;
	}

	private void updateDestination(ContentDeploymentPath path)
	{
		path.DestinationAdminServerUri = DestinationCentralAdministrationURL;
		path.DestinationServerUri = DestinationSPWebApplication;
		path.DestinationSiteCollection = destinationSiteUrl;
	}
}
