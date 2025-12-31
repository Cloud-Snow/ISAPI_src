using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.ServiceModel;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Search.Server.comadmin;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.Win32;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("e2fb2964-9264-41d9-a97e-c923d8e431a5")]
[ServiceBehavior(IncludeExceptionDetailInFaults = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class NotesWebServiceInstance : SPIisWebServiceInstance
{
	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorWebServiceName);

	public override SPActionLink ProvisionLink => new SPActionLink(GetServiceInstanceUrl() + "&Provision=1");

	public override SPActionLink UnprovisionLink => new SPActionLink(GetServiceInstanceUrl() + "&Unprovision=1");

	public NotesWebServiceInstance()
	{
	}

	internal NotesWebServiceInstance(string name, SPServer server, Microsoft.Office.Server.Search.Administration.NotesWebService service)
		: base(server, service)
	{
	}

	public override void Provision()
	{
		string text = "";
		string value = "";
		try
		{
			using RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Office Server\\16.0\\Search\\Setup\\ProtocolHandlers\\ExtraPaths");
			object value2 = registryKey.GetValue("0FF1CE16-001A-0000-0000-000000000000");
			if (!(value2 is string))
			{
				ULS.SendTraceTag(1684682864u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "The install path for Notes connector not found in the registry. Notes web service instance NOT PROVISIONED.");
				base.Status = SPObjectStatus.Disabled;
				throw new ApplicationException("Lotus Notes Installation Directory could not be found in the search registry");
			}
			text = (string)value2;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684682865u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception caught in Search Notes Provisioning. Notes web service instance NOT PROVISIONED, possible reason 'ExtraPaths' regkey not found", ex.ToString());
			base.Status = SPObjectStatus.Disabled;
			Update();
			return;
		}
		try
		{
			COMAdminCatalog cOMAdminCatalog = new COMAdminCatalogClass();
			cOMAdminCatalog.Connect("");
			COMAdminCatalogCollection cOMAdminCatalogCollection = (COMAdminCatalogCollection)cOMAdminCatalog.GetCollection("Applications");
			cOMAdminCatalogCollection.Populate();
			int count = cOMAdminCatalogCollection.Count;
			for (int i = 0; i < count; i++)
			{
				ICatalogObject catalogObject = (ICatalogObject)((ICatalogCollection)cOMAdminCatalogCollection).get_Item(i);
				if ("Notes Application" == (string)catalogObject.get_Value("Name"))
				{
					return;
				}
			}
			COMAdminCatalogObject cOMAdminCatalogObject = (COMAdminCatalogObject)cOMAdminCatalogCollection.Add();
			((ICatalogObject)cOMAdminCatalogObject).set_Value("ID", (object)"{e2fb2966-9264-41d9-a97e-c923d8e431a5}");
			((ICatalogObject)cOMAdminCatalogObject).set_Value("Name", (object)"Notes Application");
			((ICatalogObject)cOMAdminCatalogObject).set_Value("Description", (object)"Notes Web Service Application for crawling Lotus Notes");
			((ICatalogObject)cOMAdminCatalogObject).set_Value("Activation", (object)COMAdminActivationOptions.COMAdminActivationLocal);
			((ICatalogObject)cOMAdminCatalogObject).set_Value("AccessChecksLevel", (object)COMAdminAccessChecksLevelOptions.COMAdminAccessChecksApplicationLevel);
			((ICatalogObject)cOMAdminCatalogObject).set_Value("ApplicationAccessChecksEnabled", (object)true);
			((ICatalogObject)cOMAdminCatalogObject).set_Value("Authentication", (object)COMAdminAuthenticationLevelOptions.COMAdminAuthenticationNone);
			((ICatalogObject)cOMAdminCatalogObject).set_Value("ImpersonationLevel", (object)COMAdminImpersonationLevelOptions.COMAdminImpersonationImpersonate);
			cOMAdminCatalogCollection.SaveChanges();
			COMAdminCatalogCollection cOMAdminCatalogCollection2 = (COMAdminCatalogCollection)cOMAdminCatalogCollection.GetCollection("Roles", cOMAdminCatalogObject.Key);
			cOMAdminCatalogCollection2.Populate();
			COMAdminCatalogObject cOMAdminCatalogObject2 = (COMAdminCatalogObject)cOMAdminCatalogCollection2.Add();
			((ICatalogObject)cOMAdminCatalogObject2).set_Value("Name", (object)"WSS_WPG");
			cOMAdminCatalogCollection2.SaveChanges();
			COMAdminCatalogCollection cOMAdminCatalogCollection3 = (COMAdminCatalogCollection)cOMAdminCatalogCollection2.GetCollection("UsersInRole", cOMAdminCatalogObject2.Key);
			cOMAdminCatalogCollection3.Populate();
			COMAdminCatalogObject cOMAdminCatalogObject3 = (COMAdminCatalogObject)cOMAdminCatalogCollection3.Add();
			((ICatalogObject)cOMAdminCatalogObject3).set_Value("User", (object)"WSS_WPG");
			cOMAdminCatalogCollection3.SaveChanges();
			COMAdminCatalogObject cOMAdminCatalogObject4 = (COMAdminCatalogObject)cOMAdminCatalogCollection3.Add();
			((ICatalogObject)cOMAdminCatalogObject4).set_Value("User", (object)"WSS_ADMIN_WPG");
			cOMAdminCatalogCollection3.SaveChanges();
			string environmentVariable = Environment.GetEnvironmentVariable("PATH", EnvironmentVariableTarget.Machine);
			value = environmentVariable;
			Environment.SetEnvironmentVariable("PATH", environmentVariable + ";" + text, EnvironmentVariableTarget.Machine);
			RegistryKey registryKey2 = Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Office Server\\16.0\\Search\\Setup");
			object value3 = registryKey2.GetValue("InstallDirectory");
			if (!(value3 is string))
			{
				RemoveNotesApplication();
				if (!string.IsNullOrEmpty(value))
				{
					Environment.SetEnvironmentVariable("PATH", value, EnvironmentVariableTarget.Machine);
				}
				ULS.SendTraceTag(1684682867u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.Verbose, "MOSS Install Directory location could not be found in the OSS setup registry, " + text);
				throw new ApplicationException("Install Directory could not be found in the OSS setup registry");
			}
			text = (string)value3;
			ULS.SendTraceTag(1684682866u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.Verbose, "MOSS Install Directory location retrieved from OSS Setup registry entry, " + text);
			string bstrDLL = text + "bin\\NotesWebService.dll";
			Process[] processesByName = Process.GetProcessesByName("dllhost");
			Process[] array = processesByName;
			foreach (Process process in array)
			{
				process.Kill();
			}
			cOMAdminCatalog.InstallComponent("Notes Application", bstrDLL, "", "");
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1684682868u, ULSCat.msoulscat_SEARCH_PHNotes, ULSTraceLevel.High, "Exception caught in Search Notes Provisioning. Notes web service instance NOT PROVISIONED" + ex2.ToString());
			RemoveNotesApplication();
			if (!string.IsNullOrEmpty(value))
			{
				Environment.SetEnvironmentVariable("PATH", value, EnvironmentVariableTarget.Machine);
			}
			base.Status = SPObjectStatus.Disabled;
			Update();
			return;
		}
		base.Provision();
		base.Status = SPObjectStatus.Online;
		Update();
	}

	public override void Unprovision()
	{
		RemoveNotesApplication();
		base.Unprovision();
		Update();
	}

	private string GetServiceInstanceUrl()
	{
		return "Search/NotesServiceInstanceSettings.aspx?ServerId=" + base.Server.Id.ToString();
	}

	private void RemoveNotesApplication()
	{
		COMAdminCatalog cOMAdminCatalog = new COMAdminCatalogClass();
		cOMAdminCatalog.Connect("");
		COMAdminCatalogCollection cOMAdminCatalogCollection = (COMAdminCatalogCollection)cOMAdminCatalog.GetCollection("Applications");
		cOMAdminCatalogCollection.Populate();
		int count = cOMAdminCatalogCollection.Count;
		for (int i = 0; i < count; i++)
		{
			ICatalogObject catalogObject = (ICatalogObject)((ICatalogCollection)cOMAdminCatalogCollection).get_Item(i);
			if ("Notes Application" == (string)catalogObject.get_Value("Name"))
			{
				cOMAdminCatalogCollection.Remove(i);
				cOMAdminCatalogCollection.SaveChanges();
				break;
			}
		}
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		return SPServerRole.SingleServerFarm == serverRole;
	}
}
