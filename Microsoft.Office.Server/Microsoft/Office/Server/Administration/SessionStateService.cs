using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

/// <summary>Coordinates the use of the SQL session state feature in ASP.NET on a Microsoft SharePoint Server farm.</summary>
[Guid("C05D1E49-E6F0-4cc7-BF55-F2523FEC3ADF")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SessionStateService : SPService
{
	public enum QuiesceMode
	{
		Normal,
		Quiescing,
		Quiesced
	}

	internal const uint DefaultSessionTimeoutMinutes = 60u;

	internal const uint DefaultQuiescingTimeoutMinutes = 60u;

	internal const int MaxSessionTimeout = 525600;

	private const string ModificationOwner = "SessionState";

	private const string SessionStateXmlFragmentFormat = "<sessionState mode=\"SQLServer\" timeout=\"{0}\" allowCustomSqlDatabase=\"true\" sqlConnectionString=\"{1}\" />";

	internal const string Iso8601_DateTimeFormat = "yyyy-MM-ddTHH:mm:ss";

	[Obsolete]
	[Persisted]
	internal bool m_SessionStateEnabled;

	[Persisted]
	private uint m_timeout = 60u;

	[Persisted]
	private bool _quiescing;

	[Persisted]
	private string _quiesceEndTimeUtc;

	private SessionStateServiceUpdateAction _updateAction;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public bool SessionStateEnabled
	{
		get
		{
			if (_updateAction != null)
			{
				return _updateAction.IsEnableAction == true;
			}
			return Application != null;
		}
		set
		{
			ThrowIfNonFarmAdministrator();
			if (value != SessionStateEnabled)
			{
				if (_updateAction == null)
				{
					_updateAction = new SessionStateServiceUpdateAction();
				}
				_updateAction.IsEnableAction = value;
			}
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string CatalogName
	{
		get
		{
			if (!(Application == null))
			{
				return new SqlConnectionStringBuilder(Application.Database.DatabaseConnectionString).InitialCatalog;
			}
			return string.Empty;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string ServerName
	{
		get
		{
			if (!(Application == null))
			{
				return new SqlConnectionStringBuilder(Application.Database.DatabaseConnectionString).DataSource;
			}
			return string.Empty;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string DatabaseId
	{
		get
		{
			if (!(Application == null))
			{
				return Application.Database.Id.ToString();
			}
			return string.Empty;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public TimeSpan Timeout
	{
		get
		{
			return new TimeSpan(0, checked((int)m_timeout), 0);
		}
		set
		{
			ThrowIfNonFarmAdministrator();
			uint num = checked((uint)value.TotalMinutes);
			if (num != 0 && num < 525600)
			{
				m_timeout = num;
				return;
			}
			ULS.SendTraceTag(1651276082u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateService Timeout of {0} minutes must be between 0 and {1}.", value.TotalMinutes, 525600);
			throw new ArgumentOutOfRangeException("value");
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Administration.SessionStateServiceApplication" />
	/// .</returns>
	public SessionStateServiceApplication Application => GetChild<SessionStateServiceApplication>(string.Empty);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string TypeName => StringResourceManager.GetString("SessionStateServiceInstanceTypeName");

	public override string Description => StringResourceManager.GetString("SessionStateServiceDescription");

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public QuiesceMode QuiesceState
	{
		get
		{
			if (!_quiescing)
			{
				return QuiesceMode.Normal;
			}
			int num = QuiesceEndTimeUtc.CompareTo(DateTime.Now.ToUniversalTime());
			if (num > 0)
			{
				return QuiesceMode.Quiescing;
			}
			return QuiesceMode.Quiesced;
		}
	}

	private DateTime QuiesceEndTimeUtc
	{
		get
		{
			if (!DateTime.TryParseExact(_quiesceEndTimeUtc, "yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out var result))
			{
				return DateTime.MaxValue;
			}
			return result;
		}
		set
		{
			ThrowIfNonFarmAdministrator();
			if (value.Kind != DateTimeKind.Utc)
			{
				value = value.ToUniversalTime();
			}
			_quiesceEndTimeUtc = value.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Administration.SessionStateService" />
	/// .</returns>
	/// <param name="farm"></param>
	public static SessionStateService GetService(SPFarm farm)
	{
		SessionStateService sessionStateService = TryGetService(farm);
		if (sessionStateService == null)
		{
			throw new UnsupportedFeatureException(StringResourceManager.GetString("SessionStateServiceNotFound"));
		}
		return sessionStateService;
	}

	/// <summary>Gets the default <see cref="T:Microsoft.Office.Server.Administration.SessionStateService" /> for a farm.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Administration.SessionStateService" /> object corresponding to a farm if one is present; otherwise null.</returns>
	/// <param name="farm">The <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> on which to find the default <see cref="T:Microsoft.Office.Server.Administration.SessionStateService" /> object.</param>
	public static SessionStateService TryGetService(SPFarm farm)
	{
		if (farm == null)
		{
			return null;
		}
		return farm.Services.GetValue<SessionStateService>(string.Empty);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="maxDuration"></param>
	public void Quiesce(TimeSpan maxDuration)
	{
		ThrowIfNonFarmAdministrator();
		if (QuiesceState != QuiesceMode.Normal)
		{
			ULS.SendTraceTag(1651276083u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateService.Quiesce ({0}): Quiescing already enabled.", base.Name);
			throw new InvalidOperationException(StringResourceManager.GetString("QuiescingErrorServiceAlreadyQuiescing"));
		}
		double totalMinutes = maxDuration.TotalMinutes;
		if (totalMinutes < 0.0)
		{
			ULS.SendTraceTag(1651276084u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateService.Quiesce ({0}): Cannot quiesce for {1} minutes.", base.Name, totalMinutes);
			throw new ArgumentException(StringResourceManager.GetString("InvalidQuiesceFarmDurationError"), "maxDuration");
		}
		QuiesceEndTimeUtc = DateTime.Now.ToUniversalTime().AddMinutes(totalMinutes);
		_quiescing = true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public void Unquiesce()
	{
		ThrowIfNonFarmAdministrator();
		if (QuiesceState == QuiesceMode.Normal)
		{
			ULS.SendTraceTag(1651276085u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateService.Unquiesce ({0}): Quiescing not enabled.", base.Name);
			throw new InvalidOperationException(StringResourceManager.GetString("QuiescingErrorServiceNotQuiescing"));
		}
		QuiesceEndTimeUtc = DateTime.MaxValue;
		_quiescing = false;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public DateTime QuiesceEndTime()
	{
		if (QuiesceState == QuiesceMode.Normal)
		{
			ULS.SendTraceTag(1651276086u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateService.QuiesceEndTime ({0}): Quiescing not enabled.", base.Name);
			throw new InvalidOperationException(StringResourceManager.GetString("QuiescingErrorServiceNotQuiescing"));
		}
		return QuiesceEndTimeUtc;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SessionStateService()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="serviceName"></param>
	/// <param name="farm"></param>
	public SessionStateService(string serviceName, SPFarm farm)
		: base(serviceName, farm)
	{
		ULS.SendTraceTag(1633956205u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService({0}, {1}) called.", serviceName, (farm == null) ? "<null>" : farm.Id.ToString());
	}

	private void ThrowIfNonFarmAdministrator()
	{
		if (!base.Farm.CurrentUserIsAdministrator())
		{
			ULS.SendTraceTag(1651276087u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateService.ThrowIfNonFarmAdministrator ({0}): Attempting to access farm admin restricted mode.", base.Name);
			throw new SecurityException();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override void Update()
	{
		ULS.SendTraceTag(1633956206u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Update() called");
		ThrowIfNonFarmAdministrator();
		base.Update();
		if (_updateAction != null)
		{
			try
			{
				SessionStateServiceApplication sessionStateServiceApplication = Application;
				if (!_updateAction.IsEnableAction.HasValue)
				{
					if (sessionStateServiceApplication != null && sessionStateServiceApplication.Database != null && _updateAction.DatabaseParameters != null)
					{
						ULS.SendTraceTag(1651980133u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Update() updating database credentials.");
						sessionStateServiceApplication.Database.Username = _updateAction.DatabaseParameters.Username;
						sessionStateServiceApplication.Database.Password = _updateAction.DatabaseParameters.Password;
						sessionStateServiceApplication.Database.Update();
						RefreshWebConfigModificationsInternal(SPWebService.ContentService, shouldHaveModifications: true);
					}
					else
					{
						ULS.SendTraceTag(1714774894u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Update() could not update credentials because they were null or there was not a valid SessionStateServiceApplication.");
					}
				}
				else if (_updateAction.IsEnableAction == true)
				{
					ULS.SendTraceTag(1651276088u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Update() provisioning");
					try
					{
						sessionStateServiceApplication = EnsureApplication(string.Empty, null);
						if (_updateAction.DatabaseParameters != null)
						{
							sessionStateServiceApplication.Provision(_updateAction.DatabaseParameters);
						}
						else
						{
							sessionStateServiceApplication.Provision();
						}
					}
					catch (Exception)
					{
						ULS.SendTraceTag(1667708520u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateService: Update() failed to provision the Session State Service; reverting to disabled.");
						EnsureRemoveApplication(sessionStateServiceApplication);
						sessionStateServiceApplication = null;
						throw;
					}
				}
				else
				{
					ULS.SendTraceTag(1651276089u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Update() unprovisioning");
					EnsureRemoveApplication(sessionStateServiceApplication);
				}
			}
			catch (SPConcurrencyException ex2)
			{
				ULS.SendTraceTag(1633956207u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "Concurency exception happened during update of SessionStateService. Message={0}", ex2.ToString());
				throw;
			}
			finally
			{
				_updateAction = null;
			}
		}
		else
		{
			RefreshWebConfigModificationsInternal(SPWebService.ContentService, SessionStateEnabled);
		}
		ULS.SendTraceTag(1633956208u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Update() finished");
	}

	private SessionStateServiceApplication EnsureApplication(string name, SPServiceProvisioningContext provisioningContext)
	{
		ThrowIfNonFarmAdministrator();
		if (name == null)
		{
			ULS.SendTraceTag(1651276336u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.EnsureApplication name not specified.");
			throw new ArgumentNullException("name");
		}
		ULS.SendTraceTag(1633956209u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateService.EnsureApplication({0}, {1}) called.", name, (provisioningContext == null) ? "<null>" : provisioningContext.ToString());
		SessionStateServiceApplication sessionStateServiceApplication = GetChild<SessionStateServiceApplication>(name);
		if (sessionStateServiceApplication == null)
		{
			sessionStateServiceApplication = new SessionStateServiceApplication(name, this);
			sessionStateServiceApplication.Update();
			ULS.SendTraceTag(1633956210u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication \"{0}\" ({1}) created on the farm.", sessionStateServiceApplication.Name, sessionStateServiceApplication.Id.ToString());
		}
		else
		{
			ULS.SendTraceTag(1633956211u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateServiceApplication \"{0}\" ({1}) already exists on the farm.", sessionStateServiceApplication.Name, sessionStateServiceApplication.Id.ToString());
		}
		return sessionStateServiceApplication;
	}

	private static void EnsureRemoveApplication(SessionStateServiceApplication app)
	{
		if (!(app == null))
		{
			app.Unprovision(deleteData: true);
			app.Delete();
		}
	}

	public void SetDatabaseParameters(SPDatabaseParameters dbparams)
	{
		if (_updateAction == null)
		{
			_updateAction = new SessionStateServiceUpdateAction();
		}
		_updateAction.DatabaseParameters = dbparams;
	}

	internal static void RefreshWebConfigModificationsInternal(SPWebService service, bool shouldHaveModifications)
	{
		ULS.SendTraceTag(1633956214u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.RefreshWebConfigModificationsInternal([{0},{1}], {2}) called)", service.Name, service.Id.ToString(), shouldHaveModifications);
		bool flag = false;
		flag = ((!shouldHaveModifications) ? RemoveWebConfigModifications(service) : EnsureWebConfigModifications(service));
		if (flag)
		{
			ULS.SendTraceTag(1633956215u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.RefreshWebConfigModificationsInternal() is calling Update() on the default web service...");
			service.Update();
			ULS.SendTraceTag(1633956216u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.High, "SessionStateService.RefreshWebConfigModificationsInternal() is calling ApplyWebConfigModifications()");
			try
			{
				service.ApplyWebConfigModifications();
			}
			catch (InvalidOperationException ex)
			{
				ULS.SendTraceTag(1651276337u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.RefreshWebConfigModificationsInternal() exception thrown: {0}", ex.Message);
				if (ex.InnerException == null || !(ex.InnerException is SPDuplicateObjectException))
				{
					throw;
				}
				ULS.SendTraceTag(1633956217u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.RefreshWebConfigModificationsInternal() caught a SPDuplicateObjectException.");
			}
		}
		ULS.SendTraceTag(1633956218u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.RefreshWebConfigModificationsInternal() completed (changesMade={0})", flag);
	}

	private static bool RemoveWebConfigModifications(SPWebService webSvc)
	{
		if (webSvc == null)
		{
			ULS.SendTraceTag(1651276338u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.RemoveWebConfigModifications web service not specified.");
			throw new ArgumentNullException("webSvc");
		}
		ULS.SendTraceTag(1633956400u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: RemoveWebConfigModifications(svc:{0}) called.", webSvc.Name);
		bool result = false;
		IList<SPWebConfigModification> webConfigModifications = webSvc.WebConfigModifications;
		checked
		{
			for (int num = webConfigModifications.Count - 1; num >= 0; num--)
			{
				if (webConfigModifications[num].Owner == "SessionState")
				{
					ULS.SendTraceTag(1633956401u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: RemoveWebConfigModifications() removed {0}\\{1} ({2})", webConfigModifications[num].Path, webConfigModifications[num].Name, webConfigModifications[num].Value);
					webConfigModifications.RemoveAt(num);
					result = true;
				}
			}
			ULS.SendTraceTag(1633956402u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: RemoveWebConfigModifications(svc:{0}) exited (changesMade={1})", webSvc.Name, result.ToString());
			return result;
		}
	}

	private static bool EnsureWebConfigModifications(SPWebService webSvc)
	{
		if (webSvc == null)
		{
			ULS.SendTraceTag(1651276339u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService.EnsureWebConfigModifications web service not specified.");
			throw new ArgumentNullException("webSvc");
		}
		ULS.SendTraceTag(1633956403u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: EnsureWebConfigModifications(svc:{0}) called", webSvc.Name);
		bool result = false;
		SPWebConfigModification httpModulesModification = GetHttpModulesModification();
		if (TryMatchModification(httpModulesModification, webSvc.WebConfigModifications, valueMustMatch: true) == null)
		{
			ULS.SendTraceTag(1651276340u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Adding HttpModules to web.config");
			webSvc.WebConfigModifications.Add(httpModulesModification);
			result = true;
		}
		httpModulesModification = GetSessionModuleModification();
		if (TryMatchModification(httpModulesModification, webSvc.WebConfigModifications, valueMustMatch: true) == null)
		{
			ULS.SendTraceTag(1651276341u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Adding SessionModule to web.config");
			webSvc.WebConfigModifications.Add(httpModulesModification);
			result = true;
		}
		httpModulesModification = GetSessionStateModification();
		SPWebConfigModification sPWebConfigModification = TryMatchModification(httpModulesModification, webSvc.WebConfigModifications, valueMustMatch: false);
		if (sPWebConfigModification != null && sPWebConfigModification.Value != httpModulesModification.Value)
		{
			ULS.SendTraceTag(1651276342u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Removing SessionState to web.config ({0} != {1})", sPWebConfigModification.Value, httpModulesModification.Value);
			webSvc.WebConfigModifications.Remove(sPWebConfigModification);
			sPWebConfigModification = null;
		}
		if (sPWebConfigModification == null)
		{
			ULS.SendTraceTag(1651276343u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: Adding SessionState to web.config");
			webSvc.WebConfigModifications.Add(httpModulesModification);
			result = true;
		}
		ULS.SendTraceTag(1633956404u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Medium, "SessionStateService: EnsureWebConfigModifications(svc:{0}) exiting (changesMade={1})", webSvc.Name, result.ToString());
		return result;
	}

	private static SPWebConfigModification TryMatchModification(SPWebConfigModification modification, IList<SPWebConfigModification> modifications, bool valueMustMatch)
	{
		foreach (SPWebConfigModification modification2 in modifications)
		{
			if (modification2.Owner == modification.Owner && (modification2.Value == modification.Value || !valueMustMatch) && modification2.Sequence == modification.Sequence && modification2.Type == modification.Type)
			{
				return modification2;
			}
		}
		return null;
	}

	private static SPWebConfigModification GetSessionStateModification()
	{
		SessionStateService service = GetService(SPFarm.Local);
		uint num = service.m_timeout;
		if (num < 1 || num > 525600)
		{
			ULS.SendTraceTag(1651276344u, ULSCat.msoulscat_sessionstateservice, ULSTraceLevel.Verbose, "SessionStateService: GetSessionStateModification {0} minutes out of range", num);
			num = 60u;
		}
		SPWebConfigModification sPWebConfigModification = new SPWebConfigModification("sessionState", "configuration/system.web");
		sPWebConfigModification.Owner = "SessionState";
		sPWebConfigModification.Sequence = 500u;
		sPWebConfigModification.Type = SPWebConfigModification.SPWebConfigModificationType.EnsureChildNode;
		sPWebConfigModification.Value = string.Format(CultureInfo.InvariantCulture, "<sessionState mode=\"SQLServer\" timeout=\"{0}\" allowCustomSqlDatabase=\"true\" sqlConnectionString=\"{1}\" />", new object[2]
		{
			num.ToString(CultureInfo.InvariantCulture),
			service.Application.Database.DatabaseConnectionString
		});
		return sPWebConfigModification;
	}

	private static SPWebConfigModification GetSessionModuleModification()
	{
		SPWebConfigModification sPWebConfigModification = new SPWebConfigModification("add[@name='Session']", "configuration/system.webServer/modules");
		sPWebConfigModification.Owner = "SessionState";
		sPWebConfigModification.Sequence = 200u;
		sPWebConfigModification.Type = SPWebConfigModification.SPWebConfigModificationType.EnsureChildNode;
		sPWebConfigModification.Value = "<add name=\"Session\" type=\"System.Web.SessionState.SessionStateModule\" />";
		return sPWebConfigModification;
	}

	private static SPWebConfigModification GetHttpModulesModification()
	{
		SPWebConfigModification sPWebConfigModification = new SPWebConfigModification("modules", "configuration/system.webServer");
		sPWebConfigModification.Owner = "SessionState";
		sPWebConfigModification.Sequence = 1000u;
		sPWebConfigModification.Type = SPWebConfigModification.SPWebConfigModificationType.EnsureSection;
		return sPWebConfigModification;
	}
}
