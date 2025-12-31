using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileServiceUserStatisticsWebPart : UserProfileServiceStatisticsWebPartBase
{
	private bool m_isPartitioned;

	private string m_strNumTenant;

	private string m_strNumUser;

	private string m_strUserNumProp;

	private string m_strNumOrg;

	private string m_strOrgNumProp;

	public UserProfileServiceUserStatisticsWebPart()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (!m_HideWebpart)
		{
			StopProcessingRequestIfNotNeeded();
			base.RenderWebPart(writer);
			writer.WriteLine("<table width=\"100%\" cellspacing='0' cellpadding='0' border='0'>");
			string sectionTitle = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_UserProf_Title);
			UserProfileServiceStatisticsWebPartBase.RenderSectionHeader(sectionTitle, writer);
			RenderSectionContents(writer);
			writer.WriteLine("</table>");
		}
	}

	internal override void _LoadStatusAndSettings()
	{
		if (!ProfileAdminPage.CurrentApplicationProxy.CheckAdministrationAccess(UserProfileApplicationAdminRights.ManageProfiles))
		{
			m_HideWebpart = true;
			return;
		}
		SPPartitionOptions partitionOptions = SPServiceApplicationProxyUtilities.GetPartitionOptions(ProfileAdminPage.CurrentApplicationProxy);
		m_isPartitioned = partitionOptions == SPPartitionOptions.UniquePartitionPerSubscription && SPContext.Current.Site.WebApplication.IsAdministrationWebApplication;
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		SiteContext currentSiteContext = ProfileAdminPage.CurrentSiteContext;
		checked
		{
			if (m_isPartitioned)
			{
				int num = 0;
				int num2 = 0;
				int num3 = 0;
				foreach (SqlSessionSchemaPair profileDatabaseSqlSession in currentApplicationProxy.GetProfileDatabaseSqlSessions())
				{
					using SqlCommand sqlCommand = new SqlCommand();
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, "profile_Admin_GetProfileStatistics");
					SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@tenantCount", SqlDbType.Int));
					sqlParameter.Direction = ParameterDirection.Output;
					SqlParameter sqlParameter2 = sqlCommand.Parameters.Add(new SqlParameter("@userProfileCount", SqlDbType.Int));
					sqlParameter2.Direction = ParameterDirection.Output;
					SqlParameter sqlParameter3 = sqlCommand.Parameters.Add(new SqlParameter("@orgProfileCount", SqlDbType.Int));
					sqlParameter3.Direction = ParameterDirection.Output;
					profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand);
					num += (int)sqlParameter2.Value;
					num2 += (int)sqlParameter3.Value;
					num3 += (int)sqlParameter.Value;
				}
				m_strNumUser = AdminUIGlobal.ToStringWithNumberFormat(num, currentSiteContext, 0);
				m_strNumOrg = AdminUIGlobal.ToStringWithNumberFormat(num2, currentSiteContext, 0);
				m_strNumTenant = AdminUIGlobal.ToStringWithNumberFormat(num3, currentSiteContext, 0);
			}
			else
			{
				UserProfileManager userProfileManager = new UserProfileManager(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
				m_strNumUser = AdminUIGlobal.ToStringWithNumberFormat(userProfileManager.Count, currentSiteContext, 0);
				m_strUserNumProp = AdminUIGlobal.ToStringWithNumberFormat(userProfileManager.Properties.Count, currentSiteContext, 0);
				OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(currentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
				m_strNumOrg = AdminUIGlobal.ToStringWithNumberFormat(organizationProfileManager.Count, currentSiteContext, 0);
				m_strOrgNumProp = AdminUIGlobal.ToStringWithNumberFormat(organizationProfileManager.Properties.Count, currentSiteContext, 0);
			}
		}
	}

	protected virtual bool DoesHideOrgSection()
	{
		return false;
	}

	private void RenderSectionContents(HtmlTextWriter writer)
	{
		if (m_isPartitioned)
		{
			string valueToEncode = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_Tenant_Number);
			writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
			SPHttpUtility.HtmlEncode(valueToEncode, writer);
			writer.WriteLine("</td><td>");
			SPHttpUtility.HtmlEncode(m_strNumTenant, writer);
			writer.WriteLine("</td></tr>");
		}
		string valueToEncode2 = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_UserProf_Number);
		writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
		SPHttpUtility.HtmlEncode(valueToEncode2, writer);
		writer.WriteLine("</td><td>");
		SPHttpUtility.HtmlEncode(m_strNumUser, writer);
		writer.WriteLine("</td></tr>");
		if (!m_isPartitioned)
		{
			string valueToEncode3 = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_UserProf_Properties);
			writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
			SPHttpUtility.HtmlEncode(valueToEncode3, writer);
			writer.WriteLine("</td><td>");
			SPHttpUtility.HtmlEncode(m_strUserNumProp, writer);
			writer.WriteLine("</td></tr>");
		}
		if (!DoesHideOrgSection())
		{
			string valueToEncode4 = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_OrgProf_Number);
			writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
			SPHttpUtility.HtmlEncode(valueToEncode4, writer);
			writer.WriteLine("</td><td>");
			SPHttpUtility.HtmlEncode(m_strNumOrg, writer);
			writer.WriteLine("</td></tr>");
			if (!m_isPartitioned)
			{
				string valueToEncode5 = StringResourceManager.GetString(LocStringId.ManageProfAppWebPart_OrgProf_Properties);
				writer.Write("<tr class=\"ms-profilebody\"><td height=\"16px\">");
				SPHttpUtility.HtmlEncode(valueToEncode5, writer);
				writer.WriteLine("</td><td>");
				SPHttpUtility.HtmlEncode(m_strOrgNumProp, writer);
				writer.WriteLine("</td></tr>");
			}
		}
	}
}
