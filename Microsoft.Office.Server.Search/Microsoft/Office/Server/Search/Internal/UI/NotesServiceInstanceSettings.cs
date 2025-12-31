using System;
using System.Security.Permissions;
using System.Security.Principal;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI.CentralAdmin;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class NotesServiceInstanceSettings : Base
{
	protected Literal pageTitle;

	protected Literal pageTitleArea;

	protected Button cmdOK;

	protected Label lotusNotesInstallationSteps;

	protected IisWebServiceApplicationPoolSection ApplicationPoolSection;

	protected ButtonSection buttonSection;

	private SPServer m_Server;

	private Microsoft.Office.Server.Search.Administration.NotesWebServiceInstance m_notesWebServiceInstance;

	private bool m_isProvision;

	private bool m_isUnProvision;

	private string serverStringId;

	private bool IsProvisionParam()
	{
		string text = base.Request.QueryString["Provision"];
		if (text != null && text.Equals("1", StringComparison.InvariantCultureIgnoreCase))
		{
			return true;
		}
		return false;
	}

	private bool IsUnprovisionParam()
	{
		string text = base.Request.QueryString["Unprovision"];
		if (text != null && text.Equals("1", StringComparison.InvariantCultureIgnoreCase))
		{
			return true;
		}
		return false;
	}

	private void Page_PreRender(object sender, EventArgs e)
	{
		ApplicationPoolSection.Visible = false;
		if (m_isProvision)
		{
			if (!isNotesServiceApplicationAvailable())
			{
				ApplicationPoolSection.Visible = true;
			}
			cmdOK.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ProvisionNotesServiceInstance);
			lotusNotesInstallationSteps.Text = string.Format("<br> <b>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStepHeader) + "</b><br>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStep1) + "<br>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStep2) + "<br>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStep3), string.Empty);
		}
		else if (m_isUnProvision)
		{
			cmdOK.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.UnprovisionNotesServiceInstance);
			lotusNotesInstallationSteps.Text = "";
		}
		pageTitle.Text = pageTitle.Text.Replace("%1", m_Server.Name);
		pageTitleArea.Text = pageTitleArea.Text.Replace("%1", m_Server.Name);
	}

	private void Page_Init(object sender, EventArgs e)
	{
		m_isProvision = false;
		m_isUnProvision = false;
		if (IsUnprovisionParam())
		{
			m_isUnProvision = true;
		}
		else if (IsProvisionParam())
		{
			m_isProvision = true;
		}
		serverStringId = Page.Request.QueryString["ServerId"];
		if (serverStringId == null || serverStringId.Trim().Length == 0)
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IlegalServerIdParameter), string.Empty));
			return;
		}
		Guid id = new Guid(serverStringId);
		m_Server = SPFarm.Local.Servers.GetValue<SPServer>(id);
		if (m_Server == null)
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IlegalServerIdParameter), serverStringId));
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesServiceInstanceFailure));
		}
		Microsoft.Office.Server.Search.Administration.NotesWebService value = local.Services.GetValue<Microsoft.Office.Server.Search.Administration.NotesWebService>();
		if (null == value)
		{
			ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesServiceDoesNotExist));
		}
		NotesWebServiceProxy value2 = local.Services.GetValue<NotesWebServiceProxy>();
		if (null == value2)
		{
			ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesWebServiceProxyDoesNotExist));
		}
		SPServiceApplicationCollection applications = value.Applications;
		bool flag = false;
		string name = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorWebServiceName);
		foreach (Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication item in applications)
		{
			flag = true;
			name = item.Name;
		}
		Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication notesWebServiceApplication2 = null;
		NotesWebApplicationProxy notesWebApplicationProxy = null;
		if (!flag && m_isProvision)
		{
			SPIisWebServiceApplicationPool orCreateApplicationPool = ApplicationPoolSection.GetOrCreateApplicationPool();
			if (orCreateApplicationPool == null)
			{
				throw new ArgumentNullException("notesAppPool");
			}
			notesWebServiceApplication2 = Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication.Create(name, value, orCreateApplicationPool);
			notesWebServiceApplication2.Update();
			notesWebServiceApplication2.Provision();
			notesWebServiceApplication2.Status = SPObjectStatus.Online;
			notesWebServiceApplication2.Update();
			notesWebApplicationProxy = new NotesWebApplicationProxy(name, value2, notesWebServiceApplication2.Uri);
			notesWebApplicationProxy.Update();
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
			sPServiceApplicationProxyGroup.Add(notesWebApplicationProxy);
			sPServiceApplicationProxyGroup.Update();
			notesWebApplicationProxy.Provision();
			notesWebApplicationProxy.Status = SPObjectStatus.Online;
			notesWebApplicationProxy.Update();
		}
		else if (m_isProvision)
		{
			notesWebServiceApplication2 = value.Applications.GetValue<Microsoft.Office.Server.Search.Administration.NotesWebServiceApplication>(name);
			if (null == notesWebServiceApplication2)
			{
				ULS.SendTraceTag(1684891696u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Notes Web Service Application could not be found.");
				ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesWebServiceApplicationDoesNotExist));
			}
			if (notesWebServiceApplication2.Status == SPObjectStatus.Offline)
			{
				notesWebServiceApplication2.Provision();
				notesWebServiceApplication2.Status = SPObjectStatus.Online;
			}
			notesWebApplicationProxy = value2.ApplicationProxies.GetValue<NotesWebApplicationProxy>(name);
			if (null == notesWebApplicationProxy)
			{
				ULS.SendTraceTag(1684891697u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Notes Web Service Application Proxy could not be found.");
				ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesWebServiceProxyDoesNotExist));
			}
			if (notesWebApplicationProxy.Status == SPObjectStatus.Offline)
			{
				notesWebApplicationProxy.Provision();
				notesWebApplicationProxy.Status = SPObjectStatus.Online;
			}
		}
		new Guid(serverStringId);
		m_notesWebServiceInstance = m_Server.ServiceInstances.GetValue<Microsoft.Office.Server.Search.Administration.NotesWebServiceInstance>();
		if (null == m_notesWebServiceInstance)
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesServiceInstanceDoesNotExist), m_Server.Address));
			return;
		}
		try
		{
			using SPLongOperation sPLongOperation = new SPLongOperation(this);
			sPLongOperation.Begin();
			_ = m_notesWebServiceInstance.Service;
			if (m_isProvision)
			{
				if (m_notesWebServiceInstance.Status != SPObjectStatus.Online)
				{
					if (SPServer.Local == m_notesWebServiceInstance.Server && IsCurrentUserMachineAdmin())
					{
						SPObjectStatus status = m_notesWebServiceInstance.Status;
						try
						{
							m_notesWebServiceInstance.Provision();
							if (m_notesWebServiceInstance.Status == SPObjectStatus.Offline)
							{
								throw new ApplicationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorFailure));
							}
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1684891698u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The call to NotesWebServiceInstance.Provision (server '{0}') failed. Setting back to previous status '{1}'. {2}", m_notesWebServiceInstance.Server.Name, status.ToString(), ex.ToString());
							if (m_notesWebServiceInstance.Status != status)
							{
								try
								{
									m_notesWebServiceInstance.Status = status;
									m_notesWebServiceInstance.Update();
								}
								catch (Exception ex2)
								{
									ULS.SendTraceTag(1684891699u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to restore previous status on the NotesWebServiceInstance (server '{0}'). {1}", m_notesWebServiceInstance.Server.Name, ex2.ToString());
								}
							}
							ErrorUtility.RedirectToStandardErrorPage(string.Format("<br> <b>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesConnectorFailure) + "<br>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStepHeader) + "</b><br>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStep1) + "<br>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStep2) + "<br>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.LotusNotesInstallationStep3), string.Empty));
						}
					}
					else
					{
						SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(m_notesWebServiceInstance, provision: true);
						sPServiceInstanceJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
						sPServiceInstanceJobDefinition.Update();
					}
				}
			}
			else if (m_isUnProvision && m_notesWebServiceInstance.Status == SPObjectStatus.Online)
			{
				if (SPServer.Local == m_notesWebServiceInstance.Server && IsCurrentUserMachineAdmin())
				{
					SPObjectStatus status2 = m_notesWebServiceInstance.Status;
					try
					{
						m_notesWebServiceInstance.Unprovision();
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(1684891700u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The call to NotesWebServiceInstance.Provision (server '{0}') failed. Setting back to previous status '{1}'. {2}", m_notesWebServiceInstance.Server.Name, status2.ToString(), ex3.ToString());
						if (m_notesWebServiceInstance.Status != status2)
						{
							try
							{
								m_notesWebServiceInstance.Status = status2;
								m_notesWebServiceInstance.Update();
							}
							catch (Exception ex4)
							{
								ULS.SendTraceTag(1684891701u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to restore previous status on the NotesWebServiceInstance (server '{0}'). {1}", m_notesWebServiceInstance.Server.Name, ex4.ToString());
							}
						}
						ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesServiceInstanceFailure));
					}
				}
				else
				{
					SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition2 = new SPServiceInstanceJobDefinition(m_notesWebServiceInstance, provision: false);
					sPServiceInstanceJobDefinition2.Schedule = new SPOneTimeSchedule(DateTime.Now);
					sPServiceInstanceJobDefinition2.Update();
				}
			}
			sPLongOperation.End("/_admin/server.aspx", SPRedirectFlags.Trusted, Context, null);
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(1701405753u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Exception in NotesWebServiceInstance provisioning : " + ex5.ToString());
			throw ex5;
		}
	}

	private bool IsCurrentUserMachineAdmin()
	{
		WindowsPrincipal windowsPrincipal = new WindowsPrincipal(WindowsIdentity.GetCurrent());
		return windowsPrincipal.IsInRole(WindowsBuiltInRole.Administrator);
	}

	private static bool isNotesServiceApplicationAvailable()
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesServiceInstanceFailure));
		}
		Microsoft.Office.Server.Search.Administration.NotesWebService value = local.Services.GetValue<Microsoft.Office.Server.Search.Administration.NotesWebService>();
		if (null == value)
		{
			ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesServiceDoesNotExist));
		}
		NotesWebServiceProxy value2 = local.Services.GetValue<NotesWebServiceProxy>();
		if (null == value2)
		{
			ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NotesWebServiceProxyDoesNotExist));
		}
		SPServiceApplicationCollection applications = value.Applications;
		if (applications.Count <= 0)
		{
			return false;
		}
		return true;
	}
}
