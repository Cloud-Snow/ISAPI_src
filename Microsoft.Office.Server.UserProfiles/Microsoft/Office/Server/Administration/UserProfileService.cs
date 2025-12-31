using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Upgrade;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Health;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[Guid("5BCA63C6-76A3-491a-9360-AA2FC17079D5")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class UserProfileService : SPIisWebService, IServiceAdministration
{
	internal const string SerializedAclFromUpgrade = "SerializedAclFromUpgrade";

	private const string kstrCreateUserProfileServiceApplicationLink = "/_admin/NewProfileServiceApplicationSettings.aspx?scenarioid=CreateNewProfileServiceApplication";

	private const string kstrUserProfileServiceSecurityHelpTopic = "WSSCentralAdmin_FarmConfigWizUserProfile";

	public override string TypeName => StringResourceManager.GetString("UserProfileServiceInstanceTypeName");

	public override string Description => StringResourceManager.GetString("UserProfileServiceDescription");

	private static string TypeDescription
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder(StringResourceManager.GetString("UserProfileServiceInstanceTypeDescription"));
			stringBuilder.Append("<br /><a href=javascript:HelpWindowKey(\"");
			stringBuilder.Append("WSSCentralAdmin_FarmConfigWizUserProfile");
			stringBuilder.Append("\")>");
			stringBuilder.Append(StringResourceManager.GetString("UserProfileServiceInstanceTypeDescriptionSecurityHelp"));
			stringBuilder.Append("</a>");
			return stringBuilder.ToString();
		}
	}

	internal static Microsoft.Office.Server.Administration.UserProfileService Service => SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>(string.Empty);

	internal static bool IsEnabled => Service != null;

	internal new Microsoft.Office.Server.Administration.UserProfileApplicationCollection Applications => new Microsoft.Office.Server.Administration.UserProfileApplicationCollection(this);

	public UserProfileService()
	{
	}

	public UserProfileService(string name, SPFarm farm)
		: base(farm)
	{
	}

	public override void Update()
	{
		base.Update();
		SPHealthAnalyzer.RegisterRules(Assembly.GetExecutingAssembly());
	}

	public Type[] GetApplicationTypes()
	{
		return new Type[1] { typeof(Microsoft.Office.Server.Administration.UserProfileApplication) };
	}

	public SPPersistedTypeDescription GetApplicationTypeDescription(Type serviceApplicationType)
	{
		if (serviceApplicationType != typeof(Microsoft.Office.Server.Administration.UserProfileApplication))
		{
			throw new NotSupportedException();
		}
		return new SPPersistedTypeDescription(StringResourceManager.GetString("UserProfileServiceApplicationDefaultName"), TypeDescription);
	}

	public SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext)
	{
		if (serviceApplicationType != typeof(Microsoft.Office.Server.Administration.UserProfileApplication))
		{
			throw new NotSupportedException();
		}
		Microsoft.Office.Server.Administration.UserProfileApplication value = Applications.GetValue<Microsoft.Office.Server.Administration.UserProfileApplication>(name);
		if (value != null)
		{
			return value;
		}
		SPDatabaseParameters sPDatabaseParameters = SPDatabaseParameters.CreateParameters(name + "_ProfileDB", SPDatabaseParameterOptions.GenerateUniqueName);
		string text = Encoding.ASCII.GetString(Encoding.ASCII.GetBytes(name));
		SPDatabaseParameters sPDatabaseParameters2 = null;
		sPDatabaseParameters2 = ((text.CompareTo(name) != 0) ? SPDatabaseParameters.CreateParameters(Microsoft.Office.Server.Administration.SynchronizationDatabase.CreateASCIIName(), SPDatabaseParameterOptions.None) : SPDatabaseParameters.CreateParameters(name + "_SyncDB", SPDatabaseParameterOptions.GenerateUniqueName));
		SPDatabaseParameters sPDatabaseParameters3 = SPDatabaseParameters.CreateParameters(name + "_SocialDB", SPDatabaseParameterOptions.GenerateUniqueName);
		sPDatabaseParameters.Validate(SPDatabaseValidation.CreateNew);
		sPDatabaseParameters2.Validate(SPDatabaseValidation.CreateNew);
		sPDatabaseParameters3.Validate(SPDatabaseValidation.CreateNew);
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = Microsoft.Office.Server.Administration.UserProfileApplication.Create(name, this, provisioningContext?.IisWebServiceApplicationPool, sPDatabaseParameters, sPDatabaseParameters2, sPDatabaseParameters3, SPPartitionOptions.UnPartitioned);
		userProfileApplication.AutoProvisionMySiteHost = true;
		return userProfileApplication;
	}

	public SPServiceApplicationProxy CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext)
	{
		if (null == serviceApplication)
		{
			throw new ArgumentNullException("serviceApplication");
		}
		if (serviceApplication.GetType() != typeof(Microsoft.Office.Server.Administration.UserProfileApplication))
		{
			throw new NotSupportedException();
		}
		Microsoft.Office.Server.Administration.UserProfileServiceProxy userProfileServiceProxy = (Microsoft.Office.Server.Administration.UserProfileServiceProxy)base.Farm.GetObject(string.Empty, base.Farm.Id, typeof(Microsoft.Office.Server.Administration.UserProfileServiceProxy));
		if (null == userProfileServiceProxy)
		{
			throw new InvalidOperationException();
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy value = userProfileServiceProxy.ApplicationProxies.GetValue<Microsoft.Office.Server.Administration.UserProfileApplicationProxy>(name);
		if (value != null)
		{
			return value;
		}
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = serviceApplication as Microsoft.Office.Server.Administration.UserProfileApplication;
		return new Microsoft.Office.Server.Administration.UserProfileApplicationProxy(name, userProfileServiceProxy, userProfileApplication.Uri, SPPartitionOptions.UnPartitioned);
	}

	public override SPAdministrationLink GetCreateApplicationLink(Type serviceApplicationType)
	{
		if (serviceApplicationType != typeof(Microsoft.Office.Server.Administration.UserProfileApplication))
		{
			throw new NotSupportedException();
		}
		return new SPAdministrationLink("/_admin/NewProfileServiceApplicationSettings.aspx?scenarioid=CreateNewProfileServiceApplication");
	}

	public SPServiceApplication ExtractSharedApplication(SharedResourceProvider12 sharedResourceProvider12, Type serviceApplicationType)
	{
		if (null == sharedResourceProvider12)
		{
			throw new ArgumentNullException("sharedResourceProvider12");
		}
		if (serviceApplicationType != typeof(Microsoft.Office.Server.Administration.UserProfileApplication))
		{
			throw new NotSupportedException();
		}
		string text = sharedResourceProvider12.Name + "_UserProfile";
		Microsoft.Office.Server.Administration.UserProfileApplication value = Applications.GetValue<Microsoft.Office.Server.Administration.UserProfileApplication>(text);
		if (value != null)
		{
			return value;
		}
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(sharedResourceProvider12.ServiceDatabaseConnectionString);
		SPDatabaseParameters sPDatabaseParameters = SPDatabaseParameters.CreateParameters(text, sqlConnectionStringBuilder.DataSource, sqlConnectionStringBuilder.UserID, sqlConnectionStringBuilder.Password, null, SPDatabaseParameterOptions.GenerateUniqueName);
		SPDatabaseParameters sPDatabaseParameters2 = SPDatabaseParameters.CreateParameters(text, sqlConnectionStringBuilder.DataSource, sqlConnectionStringBuilder.UserID, sqlConnectionStringBuilder.Password, null, SPDatabaseParameterOptions.GenerateUniqueName);
		SPDatabaseParameters sPDatabaseParameters3 = SPDatabaseParameters.CreateParameters(text, sqlConnectionStringBuilder.DataSource, sqlConnectionStringBuilder.UserID, sqlConnectionStringBuilder.Password, null, SPDatabaseParameterOptions.GenerateUniqueName);
		sharedResourceProvider12.CloneServiceDatabase(sPDatabaseParameters.Database);
		sPDatabaseParameters.Validate(SPDatabaseValidation.AttachExisting);
		sPDatabaseParameters2.Validate(SPDatabaseValidation.CreateNew);
		sPDatabaseParameters3.Validate(SPDatabaseValidation.CreateNew);
		value = Microsoft.Office.Server.Administration.UserProfileApplication.Create(text, this, sharedResourceProvider12.ApplicationPool, sPDatabaseParameters, sPDatabaseParameters2, sPDatabaseParameters3, SPPartitionOptions.UnPartitioned);
		if (value.WasCreated)
		{
			throw new InvalidOperationException();
		}
		value.NeedsUpgrade = true;
		IDictionary<string, object> sharedObjectProperties = sharedResourceProvider12.GetSharedObjectProperties(new Guid("84F4E554-5D34-4c29-9E7E-9D4075971819"));
		value.SetPersistedV12Properties(sharedObjectProperties);
		return value;
	}
}
