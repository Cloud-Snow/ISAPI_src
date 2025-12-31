using System;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Upgrade;

[TargetSchemaVersion("14.0.1.0")]
internal sealed class SessionStateSharedApplicationAction : SessionStateSharedResourceProvider12Action
{
	public override string Description => "Upgrades SessionStateSharedApplications to StateServiceApplications and StateServiceApplicationProxies.";

	public override void Upgrade()
	{
		try
		{
			string name = base.SharedResourceProvider12.Name;
			bool flag = SPFarm.Local != null && SessionStateService.GetService(SPFarm.Local).m_SessionStateEnabled;
			base.Log.InfoTag(2467670u, string.Format(CultureInfo.InvariantCulture, "Started SessionStateSharedApplicationAction.Upgrade: {0} ({1})", new object[2] { Description, name }));
			if (flag)
			{
				StateService service = StateService.GetService(SPFarm.Local);
				IServiceAdministration serviceAdministration = service;
				SPServiceProvisioningContext provisioningContext = null;
				base.Log.InfoTag(2467671u, "Starting to create application and proxy. Name: " + name);
				StateServiceApplication stateServiceApplication = (StateServiceApplication)serviceAdministration.CreateApplication(name + "_StateServiceApp", typeof(StateServiceApplication), provisioningContext);
				stateServiceApplication.ServiceApplicationProxyGroup = base.SharedResourceProvider12.ProxyGroup;
				stateServiceApplication.Update();
				stateServiceApplication.Provision();
				StateServiceApplicationProxy stateServiceApplicationProxy = (StateServiceApplicationProxy)serviceAdministration.CreateProxy(name + "_StateServiceAppProxy", stateServiceApplication, provisioningContext);
				stateServiceApplicationProxy.Update();
				stateServiceApplicationProxy.Provision();
				base.Log.InfoTag(2467672u, "Finished creating application and proxy.");
				RegisterProxy(stateServiceApplicationProxy);
			}
			else
			{
				base.Log.InfoTag(2467673u, "Skipping SessionStateSharedApplicationAction since the SessionStateService was not enabled. Name: " + name);
			}
		}
		catch (Exception ex)
		{
			base.Log.InfoTag(2467674u, "SessionStateSharedApplicationAction.Upgrade encountered an unexpected exception.");
			base.Log.InfoTag(2467675u, ex.ToString());
			base.Log.InfoTag(2467676u, ex.StackTrace);
			throw;
		}
		finally
		{
			base.Log.InfoTag(2467677u, "Finished SessionStateSharedApplicationAction.Upgrade");
		}
	}
}
