using System;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents an alert, which generates a notification when new content is added to the content index that matches a specified search term.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchAlert
{
	private SPAlert m_InnerAlert;

	private SPAlertCollection m_SPAlertCollection;

	private AlertChangeType m_AlertChangeType;

	public static string PropBagKey_ChangeType => "AlertChangeType";

	public static string PropBagKey_AlertBaselineTime => "AlertBaselineTime";

	/// <summary>Gets or sets the type of change that should generate the search alert.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.AlertChangeType" /> enumeration.</returns>
	public AlertChangeType ChangeType
	{
		get
		{
			return m_AlertChangeType;
		}
		set
		{
			m_AlertChangeType = value;
			m_InnerAlert.EventTypeBitmask = (int)m_AlertChangeType;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPAlert" />
	/// .</returns>
	public SPAlert InnerAlert => m_InnerAlert;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.SearchAlert" /> class.</summary>
	/// <param name="site"></param>
	/// <param name="alertQuery"> The query text for the search alert.</param>
	internal SearchAlert(SPSite site, Query alertQuery)
		: this(site)
	{
		m_InnerAlert.AlertType = SPAlertType.Custom;
		m_InnerAlert.MatchId = Guid.Empty;
		if (alertQuery == null || alertQuery.AlertInfo == null)
		{
			string text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_InvalidQueryForAlert_Error), new object[1] { Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_QueryIsNull_Error) });
			ULS.SendTraceTag(1684812654u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}", text);
			throw new ArgumentException(text);
		}
		ChangeType = alertQuery.AlertInfo.ChangeType;
		m_InnerAlert.AlwaysNotify = true;
		m_InnerAlert.Title = alertQuery.QueryText;
		if (site.WebApplication == null)
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_InvalidQueryForAlert_Error), new object[1] { Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_WebAppIsNull_Error) });
			ULS.SendTraceTag(1684812655u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}", text2);
			throw new ArgumentException(text2);
		}
		using (SPWeb sPWeb = site.OpenWeb())
		{
			if (sPWeb == null)
			{
				throw new ArgumentNullException("web");
			}
			SPWebService wssService = (SPWebService)site.WebApplication.Parent;
			SPAlertTemplateCollection sPAlertTemplateCollection = new SPAlertTemplateCollection(wssService);
			SPAlertTemplate value = sPAlertTemplateCollection.GetValue<SPAlertTemplate>(Microsoft.Office.Server.Search.Query.SearchAlertHandler._searchTemplateName);
			ULS.SendTraceTag(1719153785u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "New Search alert: Template '{0}' {1}. Site name: '{2}'; Site url: '{3}'.", Microsoft.Office.Server.Search.Query.SearchAlertHandler._searchTemplateName, (value == null) ? " doesn't exist" : "exists", sPWeb.Name, sPWeb.Url);
			if (value == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.Query.SearchAlertHandler._searchTemplateName);
			}
			m_InnerAlert.AlertTemplate = value;
		}
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlTextWriter xmlWriter = new XmlTextWriter(stringWriter);
		try
		{
			alertQuery.Execute();
		}
		catch (Exception ex)
		{
			string text3 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_InvalidQueryForAlert_Error), new object[1] { ex.Message });
			ULS.SendTraceTag(1684812657u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}", text3);
			throw new ArgumentException(text3, ex);
		}
		alertQuery.SerializeQuery(xmlWriter);
		m_InnerAlert.Properties["p_query"] = stringWriter.ToString();
	}

	/// <summary>Updates the search alert with any changes made.</summary>
	public void Update()
	{
		m_InnerAlert.Update();
	}

	/// <summary>Deletes the search alert.</summary>
	public void Delete()
	{
		m_SPAlertCollection.Delete(m_InnerAlert.ID);
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.Query" />
	/// .</returns>
	public Query CreateSearchQuery()
	{
		using SPSite site = m_InnerAlert.User.Alerts.Site;
		return CreateSearchQuery(site);
	}

	internal SearchAlert(SPSite site)
	{
		using SPWeb sPWeb = site.OpenWeb();
		m_SPAlertCollection = sPWeb.CurrentUser.Alerts;
		m_InnerAlert = m_SPAlertCollection.Add();
		m_InnerAlert.AlertFrequency = SPAlertFrequency.Daily;
		m_InnerAlert.AlertTime = DateTime.Now.AddDays(1.0);
	}

	internal SearchAlert(SPAlertCollection alertCollection, SPAlert alert)
	{
		m_InnerAlert = alert;
		m_SPAlertCollection = alertCollection;
		m_AlertChangeType = (AlertChangeType)0;
		if ((m_InnerAlert.EventTypeBitmask & 1) != 0)
		{
			m_AlertChangeType |= AlertChangeType.Discovered;
		}
		if ((m_InnerAlert.EventTypeBitmask & 2) != 0)
		{
			m_AlertChangeType |= AlertChangeType.Modified;
		}
	}

	internal Query CreateSearchQuery(SPSite site)
	{
		Query query = null;
		string text = m_InnerAlert.Properties["p_query"];
		if (text == null || text.Trim().Length == 0)
		{
			ULS.SendTraceTag(1684812658u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_EmptySerializedQuery_Error));
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_EmptySerializedQuery_Error));
		}
		XmlTextReader xmlTextReader = null;
		try
		{
			xmlTextReader = new XmlTextReader(new StringReader(text));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlTextReader.MoveToContent();
			string attribute = xmlTextReader.GetAttribute("KeywordType");
			if (attribute == null || attribute.Trim().Length == 0)
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), new object[1] { "KeywordType" });
				ULS.SendTraceTag(1684812659u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}", text2);
				throw new ArgumentException(text2);
			}
			if (Convert.ToBoolean(attribute, CultureInfo.InvariantCulture))
			{
				query = new KeywordQuery(site);
				StringEnumerator enumerator = Microsoft.Office.Server.Search.Query.Configuration.Properties.GetEnumerator();
				try
				{
					while (enumerator.MoveNext())
					{
						string current = enumerator.Current;
						((KeywordQuery)query).SelectProperties.Add(current);
					}
				}
				finally
				{
					if (enumerator is IDisposable disposable)
					{
						disposable.Dispose();
					}
				}
				((KeywordQuery)query).SelectProperties.Add("DiscoveredTime");
				((KeywordQuery)query).SelectProperties.Add("ModifiedBy");
				((KeywordQuery)query).SelectProperties.Add("DisplayAuthor");
				query.EnableInterleaving = false;
				query.Properties["EnableStacking"] = true;
			}
			else
			{
				query = new FullTextSqlQuery(site);
			}
			query.DeserializeQuery(xmlTextReader);
		}
		catch (Exception ex)
		{
			string text3 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_ReCreateQueryFailed_Error), new object[1] { ex.Message + ex.StackTrace });
			ULS.SendTraceTag(1684812660u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "{0}", text3);
			throw new ArgumentException(text3, ex);
		}
		finally
		{
			xmlTextReader?.Close();
		}
		query.ResultTypes |= ResultType.RelevantResults;
		return query;
	}
}
