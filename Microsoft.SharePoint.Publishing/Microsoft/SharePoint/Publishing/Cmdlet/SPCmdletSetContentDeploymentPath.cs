using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("Set", "SPContentDeploymentPath", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetContentDeploymentPath : SPSetCmdletBase<ContentDeploymentPath>
{
	private const string AuthenticationTypeWindows = "NTLM";

	private const string AuthenticationTypeBasic = "Basic";

	private ContentDeploymentPath path;

	private bool needToUpdateAuthentication;

	private string authenticationType;

	private bool needToUpdatePathAccount;

	private string pathUserId;

	private string pathPassWord;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPContentDeploymentPathPipeBind Identity
	{
		get
		{
			return GetProp<SPContentDeploymentPathPipeBind>("Identity");
		}
		set
		{
			SetProp("Identity", value);
		}
	}

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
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

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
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

	[Parameter(Mandatory = false)]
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

	[Parameter(Mandatory = false)]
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
		CommonUtilities.ConfirmNotNull(Identity, "Identity");
		path = Identity.Read();
		validateAuthentication();
	}

	private void validateAuthentication()
	{
		needToUpdateAuthentication = false;
		needToUpdatePathAccount = false;
		if (base.Fields.Contains("Authentication"))
		{
			if (Authentication != PathAuthenticationOption.Basic && Authentication != PathAuthenticationOption.Windows)
			{
				throw new ArgumentException(Resources.GetString("CmdletParameterAuthenticationErrorMessage"));
			}
			needToUpdateAuthentication = true;
			if (Authentication == PathAuthenticationOption.Basic)
			{
				authenticationType = "Basic";
			}
			else
			{
				authenticationType = "NTLM";
			}
		}
		if (base.Fields.Contains("PathAccount"))
		{
			CommonUtilities.ConfirmNotNull(PathAccount, "PathAccount");
			needToUpdatePathAccount = true;
			pathUserId = PathAccount.UserName;
			pathPassWord = SPSecureString.ToString(PathAccount.Password);
		}
	}

	protected override void UpdateDataObject()
	{
		if (Name != null)
		{
			path.Name = Name;
		}
		if (Description != null)
		{
			path.Description = Description;
		}
		if (DestinationCentralAdministrationURL != null)
		{
			path.DestinationAdminServerUri = DestinationCentralAdministrationURL;
		}
		if (base.Fields.Contains("DeploySecurityInformation"))
		{
			path.IncludeSecurity = DeploySecurityInformation;
		}
		if (base.Fields.Contains("KeepTemporaryFilesOptions"))
		{
			path.KeepTemporaryFiles = KeepTemporaryFilesOptions;
		}
		updateBooleanParameter();
		updateAuthentication();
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

	private void updateBooleanParameter()
	{
		if (base.Fields.Contains("DeployUserNamesEnabled"))
		{
			if (DeployUserNamesEnabled.IsPresent)
			{
				path.IncludeUserInfoDateTime = SPImportUserInfoDateTimeOption.ImportAll;
			}
			else
			{
				path.IncludeUserInfoDateTime = SPImportUserInfoDateTimeOption.ReplaceUserWithSystemAccount;
			}
		}
		if (base.Fields.Contains("EventReceiversEnabled"))
		{
			path.EnableEventReceivers = EventReceiversEnabled.IsPresent;
		}
		if (base.Fields.Contains("CompressionEnabled"))
		{
			path.EnableCompression = CompressionEnabled.IsPresent;
		}
		if (base.Fields.Contains("PathEnabled"))
		{
			path.IsPathEnabled = PathEnabled.IsPresent;
		}
	}

	private void updateAuthentication()
	{
		if (needToUpdateAuthentication)
		{
			path.AuthenticationType = authenticationType;
		}
		if (needToUpdatePathAccount)
		{
			path.UserId = pathUserId;
			path.Password = pathPassWord;
		}
	}
}
