using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[Guid("D56CAC61-2924-49fb-A4F1-58D1085A9CFD")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SessionStateServiceApplication : SPServiceApplication
{
	[Persisted]
	private SessionStateDatabase database;

	public override string TypeName => StringResourceManager.GetString("SessionStateServiceInstanceTypeName");

	public override string DisplayName => TypeName;

	public SessionStateDatabase Database => database;

	internal static SPPersistedTypeDescription GetTypeDescription()
	{
		return new SPPersistedTypeDescription(StringResourceManager.GetString("SessionStateServiceApplicationName"), StringResourceManager.GetString("SessionStateServiceApplicationDescription"));
	}

	[Obsolete("This method is reserved for SharePoint adminstration only.")]
	public SessionStateServiceApplication()
	{
	}

	public SessionStateServiceApplication(string name, SessionStateService service)
		: base(name, service)
	{
		if (name == null)
		{
			ULS.SendTraceTag(1651276345u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateServiceApplication.SessionStateServiceApplication() No name specified");
			throw new ArgumentNullException("name");
		}
		if (service == null)
		{
			ULS.SendTraceTag(1651322928u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateServiceApplication.SessionStateServiceApplication() No service specified ({0})", name);
			throw new ArgumentNullException("service");
		}
		SessionStateService sessionStateService = SessionStateService.TryGetService(base.Farm);
		ULS.SendTraceTag(1630888247u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication: Created with name \"{0}\" (service is local:{1}).", name, sessionStateService == service);
	}

	protected override void OnDependentProcessIdentityChanged()
	{
		ULS.SendTraceTag(1651322931u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "OnDependentProcessIdentityChanged() called on SessionStateServiceApplication ({0} ({1})", base.Name, base.Id);
		base.OnDependentProcessIdentityChanged();
		List<SecurityIdentifier> list = new List<SecurityIdentifier>();
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		if (null != local)
		{
			SPApplicationPool applicationPool = local.ApplicationPool;
			if (null != applicationPool)
			{
				SecurityIdentifier currentSecurityIdentifier = applicationPool.CurrentSecurityIdentifier;
				if (null != currentSecurityIdentifier && !list.Contains(currentSecurityIdentifier))
				{
					list.Add(currentSecurityIdentifier);
				}
			}
		}
		if (list.Count == 0)
		{
			ULS.SendTraceTag(1681011555u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateServiceApplication.OnDependentProcessIdentityChanged(): No security identifier found for the administration webapp.");
		}
		SPWebService contentService = SPWebService.ContentService;
		if (null != contentService)
		{
			foreach (SPApplicationPool applicationPool2 in contentService.ApplicationPools)
			{
				SecurityIdentifier currentSecurityIdentifier2 = applicationPool2.CurrentSecurityIdentifier;
				if (null != currentSecurityIdentifier2 && !list.Contains(currentSecurityIdentifier2))
				{
					list.Add(currentSecurityIdentifier2);
				}
			}
		}
		GrantAccessInternal(list);
	}

	private void GrantAccessInternal(IEnumerable<SecurityIdentifier> securityIdentifiers)
	{
		ULS.SendTraceTag(1630888248u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "GrantAccessInternal() called on SessionStateServiceApplication ([{0}, {1}])", base.Name, base.Id);
		if (securityIdentifiers == null)
		{
			return;
		}
		foreach (SecurityIdentifier securityIdentifier in securityIdentifiers)
		{
			Database.GrantAccessInternal(securityIdentifier);
		}
	}

	public override void Provision()
	{
		ULSCat msoulscat_sessionstateservice = ULSCat.msoulscat_sessionstateservice;
		object[] array = new object[2] { base.Name, null };
		_ = base.Id;
		array[1] = base.Id.ToString();
		ULS.SendTraceTag(1630888249u, msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication.Provision() called ([{0}, {1}]).", array);
		if (!base.Farm.CurrentUserIsAdministrator())
		{
			ULS.SendTraceTag(1651322932u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateServiceApplication.Provision ({0}): Attempting to access farm admin restricted mode.", base.Name);
			throw new SecurityException();
		}
		SPDatabaseParameters databaseParameters = SPDatabaseParameters.CreateParameters("SessionStateService", SPDatabaseParameterOptions.GenerateUniqueName);
		Provision(databaseParameters);
	}

	internal void Provision(SPDatabaseParameters databaseParameters)
	{
		ULS.SendTraceTag(1651650865u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication.Provision() called ({0} [{1}])({2}).", base.Name, base.Id.ToString(), (databaseParameters == null) ? "<null>" : databaseParameters.ToString());
		if (Database == null)
		{
			CreateAndProvision(databaseParameters);
		}
		else
		{
			ULS.SendTraceTag(1630888289u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication.Provision() is not creating a new database since it already has at least one.");
		}
	}

	private void CreateAndProvision(SPDatabaseParameters databaseParameters)
	{
		ULS.SendTraceTag(1630888290u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication.CreateAndProvision() called.");
		databaseParameters.Validate(SPDatabaseValidation.CreateNew);
		databaseParameters.EnsureServiceInstance();
		bool flag = false;
		try
		{
			database = new SessionStateDatabase(databaseParameters);
			database.Update();
			database.Provision();
			Update();
			OnDependentProcessIdentityChanged();
			base.Provision();
			flag = true;
			SessionStateService.RefreshWebConfigModificationsInternal(SPWebService.ContentService, shouldHaveModifications: true);
			ULSCat msoulscat_sessionstateservice = ULSCat.msoulscat_sessionstateservice;
			object[] array = new object[3] { database.Name, null, null };
			_ = database.Id;
			array[1] = database.Id.ToString();
			array[2] = database.Exists.ToString(CultureInfo.InvariantCulture);
			ULS.SendTraceTag(1630888291u, msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication.CreateAndProvision() Created database {0} ({1}) (Exists={2})", array);
		}
		finally
		{
			if (!flag && database != null)
			{
				SPDatabase sPDatabase = database;
				database = null;
				if (sPDatabase.Status == SPObjectStatus.Online)
				{
					sPDatabase.Unprovision();
				}
				sPDatabase.Delete();
			}
		}
	}

	public override void Unprovision(bool deleteData)
	{
		ULS.SendTraceTag(1630888292u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication.Unprovision() called (Database specified={0}, Id={1})", (database == null) ? "false" : "true", (database == null) ? "<null>" : database.Id.ToString());
		if (!base.Farm.CurrentUserIsAdministrator())
		{
			ULS.SendTraceTag(1651322933u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateServiceApplication.Unprovision ({0}): Attempting to access farm admin restricted mode.", base.Name);
			throw new SecurityException();
		}
		base.Unprovision(deleteData);
		if (database != null)
		{
			SessionStateDatabase sessionStateDatabase = database;
			database = null;
			Update();
			if (deleteData)
			{
				sessionStateDatabase.Unprovision();
			}
			sessionStateDatabase.Delete();
		}
		SessionStateService.RefreshWebConfigModificationsInternal(SPWebService.ContentService, shouldHaveModifications: false);
	}
}
