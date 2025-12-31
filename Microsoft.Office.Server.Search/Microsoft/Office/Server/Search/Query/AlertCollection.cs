using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.Search.Query.SearchAlert" /> objects for a specified <see cref="T:Microsoft.SharePoint.SPSite" />. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class AlertCollection : IEnumerable
{
	private Dictionary<Guid, SearchAlert> m_Alerts;

	private SPSite m_Site;

	private static string _strName = "Name";

	/// <summary>Gets the specified search alert from the collection of alerts for site.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Query.SearchAlert" /> object that represents the alert.</returns>
	/// <param name="alertID"> A GUID that identifies the search alert.</param>
	public SearchAlert this[Guid alertID] => m_Alerts[alertID];

	/// <summary>Gets the site for the alert collection.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site.</returns>
	public SPSite Site => m_Site;

	/// <summary>Gets the number of search alerts in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of search alerts.</returns>
	public int Count => m_Alerts.Count;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.AlertCollection" /> class.</summary>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object specifying the site.</param>
	public AlertCollection(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		m_Site = site;
		using SPWeb sPWeb = site.OpenWeb();
		SPAlertCollection alerts = sPWeb.CurrentUser.Alerts;
		m_Alerts = new Dictionary<Guid, SearchAlert>(alerts.Count);
		foreach (SPAlert item in alerts)
		{
			XmlDocument xmlDocument = new XmlDocument();
			XmlReaderSettings settings = new XmlReaderSettings
			{
				CloseInput = true,
				XmlResolver = null
			};
			using (XmlReader reader = XmlReader.Create(new StringReader(item.AlertTemplate.Xml), settings))
			{
				xmlDocument.Load(reader);
			}
			XmlElement documentElement = xmlDocument.DocumentElement;
			string value = documentElement.Attributes.GetNamedItem(_strName).Value;
			if (string.Compare(value, Microsoft.Office.Server.Search.Query.SearchAlertHandler._searchTemplateName, StringComparison.InvariantCultureIgnoreCase) == 0)
			{
				m_Alerts.Add(item.ID, new SearchAlert(alerts, item));
			}
		}
	}

	/// <summary>Returns an enumerator to iterate through the alert collection.</summary>
	/// <returns>Returns an 
	/// <see cref="T:System.Collections.IEnumerator" /> that you can use to iterate through the collection.</returns>
	IEnumerator IEnumerable.GetEnumerator()
	{
		return m_Alerts.Values.GetEnumerator();
	}

	/// <summary>Returns a Boolean value that indicates whether the specified search alert exists in the alert collection. </summary>
	/// <returns>true if the search alert exists in the alert collection; otherwise false.</returns>
	/// <param name="alertID"> A GUID that identifies the search alert.</param>
	public bool Exists(Guid alertID)
	{
		return m_Alerts.ContainsKey(alertID);
	}
}
