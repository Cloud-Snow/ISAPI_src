using System;
using System.Xml;

namespace Microsoft.Office.Server.Search.Administration.TopologyExport;

public sealed class AdminTopologySettings
{
	private TopologyComponentState componenetState;

	private Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState summaryState = Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState.Online;

	private DatabaseSettings adminDatabase;

	private string adminComponentServer;

	internal TopologyComponentState State
	{
		get
		{
			return componenetState;
		}
		set
		{
			componenetState = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.AdminComponentSummaryState SummaryState => summaryState;

	public DatabaseSettings AdminDatabase
	{
		get
		{
			if (adminDatabase == null)
			{
				adminDatabase = new DatabaseSettings();
			}
			return adminDatabase;
		}
	}

	public string AdminComponentServer
	{
		get
		{
			return adminComponentServer;
		}
		set
		{
			adminComponentServer = value;
			State = TopologyComponentState.Updated;
		}
	}

	internal void CopyFrom(SearchServiceApplication searchApp, TopologySelection topologySelection)
	{
		AdminDatabase.CopyFrom(searchApp.SearchAdminDatabase);
		AdminComponentServer = searchApp.AdminComponent.ServerName;
		summaryState = searchApp.AdminComponent.SummaryState;
		if (topologySelection == TopologySelection.Active)
		{
			State = TopologyComponentState.NoChanges;
		}
	}

	internal void FromXml(XmlNode xmlNode)
	{
		XmlNode xmlNode2 = xmlNode["AdminComponentServer"];
		if (xmlNode2 != null)
		{
			AdminComponentServer = xmlNode2.InnerText;
		}
		XmlNode xmlNode3 = xmlNode["AdminDatabase"];
		if (xmlNode3 != null)
		{
			AdminDatabase.FromXml(xmlNode3);
		}
		XmlNode xmlNode4 = xmlNode["State"];
		if (xmlNode4 != null)
		{
			State = (TopologyComponentState)Enum.Parse(typeof(TopologyComponentState), xmlNode4.InnerText);
		}
		else
		{
			State = TopologyComponentState.NoChanges;
		}
	}

	internal void WriteXml(XmlWriter writer, TopologySettingsXmlOptions options)
	{
		writer.WriteElementString("AdminComponentServer", AdminComponentServer);
		writer.WriteStartElement("AdminDatabase");
		AdminDatabase.WriteXml(writer, options);
		if ((options & TopologySettingsXmlOptions.WriteForTopolgyUI) > TopologySettingsXmlOptions.None)
		{
			writer.WriteElementString("State", State.ToString());
		}
		writer.WriteEndElement();
	}

	public AdminTopologySettings()
	{
	}
}
