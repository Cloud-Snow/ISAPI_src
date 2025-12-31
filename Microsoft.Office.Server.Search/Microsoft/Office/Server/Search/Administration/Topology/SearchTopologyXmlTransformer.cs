using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.TopologyExport;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal static class SearchTopologyXmlTransformer
{
	internal const string NameSpaceUriO15 = "http://schemas.microsoft.com/office/2012/search/topology";

	internal const string NameSpaceUriO14 = "http://schemas.microsoft.com/office/2009/SearchTopology";

	private const string XmlElementTagComponent = "Component";

	private const string XmlElementTagComponents = "Components";

	private const string XmlElementTagTopology = "Topology";

	private const string XmlElementTagStores = "Stores";

	private const string XmlElementTagDatabases = "Databases";

	private const string XmlElementTagDatabase = "Database";

	private const string XmlElementTagType = "Type";

	private const string XmlElementTagName = "Name";

	private const string XmlElementTagServerName = "Server";

	private const string XmlElementTagProperty = "Property";

	private const string XmlElementTagKey = "Key";

	private const string XmlElementTagValue = "Value";

	private const string XmlElementTagId = "Id";

	private const string XmlElementTagSearchServiceApplicationId = "SearchServiceApplicationId";

	private const string XmlElementTagSearchServiceApplicationObjectId = "SearchServiceApplicationObjectId";

	private const string XmlElementTagCreationDate = "CreationDate";

	private const string XmlElementTagQueryGraph = "QueryGraph";

	internal static void WriteTopologyToXml(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology, TopologySettings topologySettings, XmlWriter xmlWriter)
	{
		ULS.SendTraceTag(1393053u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting to write topology to xml.");
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Topology");
		xmlDocument.AppendChild(xmlElement);
		XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("xmlns");
		xmlAttribute.Value = "http://schemas.microsoft.com/office/2012/search/topology";
		xmlElement.Attributes.Append(xmlAttribute);
		XmlElement xmlElement2 = xmlDocument.CreateElement("SearchServiceApplicationId");
		xmlElement2.InnerText = topologySettings.ApplicationName;
		xmlElement.AppendChild(xmlElement2);
		XmlElement xmlElement3 = xmlDocument.CreateElement("SearchServiceApplicationObjectId");
		xmlElement3.InnerText = topologySettings.Id.ToString();
		xmlElement.AppendChild(xmlElement3);
		XmlElement xmlElement4 = xmlDocument.CreateElement("CreationDate");
		xmlElement4.InnerText = DateTime.UtcNow.ToString("yyyy-MM-dd\\THH:mm:ss.fff\\Z", CultureInfo.InvariantCulture);
		xmlElement.AppendChild(xmlElement4);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
		{
			XmlElement xmlElement5 = xmlDocument.CreateElement("QueryGraph");
			xmlElement5.InnerText = searchTopology.QueryGraph.ToString();
			xmlElement.AppendChild(xmlElement5);
		}
		XmlElement xmlElement6 = xmlDocument.CreateElement("Components");
		xmlElement.AppendChild(xmlElement6);
		ULS.SendTraceTag(1393054u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Adding components to xml.");
		for (int i = 0; i < searchTopology.Components.Count; i++)
		{
			XmlElement newChild = ConvertComponentToXmlElement(searchTopology.Components[i], xmlDocument);
			xmlElement6.AppendChild(newChild);
		}
		ULS.SendTraceTag(1393055u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Adding store elements to xml.");
		XmlElement xmlElement7 = xmlDocument.CreateElement("Stores");
		xmlElement.AppendChild(xmlElement7);
		XmlElement xmlElement8 = xmlDocument.CreateElement("Databases");
		xmlElement7.AppendChild(xmlElement8);
		ULS.SendTraceTag(1393056u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Adding databases to xml. starting with admin database.");
		DatabaseSettings adminDatabase = topologySettings.AdminTopology.AdminDatabase;
		XmlElement newChild2 = ConvertDatabaseToXmlElement(Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.Admin, adminDatabase, xmlDocument);
		xmlElement8.AppendChild(newChild2);
		if (topologySettings.SearchSettingsTopology.Database.IsValid)
		{
			DatabaseSettings database = topologySettings.SearchSettingsTopology.Database;
			XmlElement newChild3 = ConvertDatabaseToXmlElement(Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.SearchSettings, database, xmlDocument);
			xmlElement8.AppendChild(newChild3);
		}
		foreach (AnalyticsReportingStoreSettings analyticsReportingStore in topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores)
		{
			ULS.SendTraceTag(1393057u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Adding analytics database: {0} to xml.", analyticsReportingStore.Database.Name);
			XmlElement newChild4 = ConvertDatabaseToXmlElement(Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.AnalyticsReporting, analyticsReportingStore.Database, xmlDocument);
			xmlElement8.AppendChild(newChild4);
		}
		foreach (CrawlStoreSettings crawlStore in topologySettings.CrawlTopology.CrawlStores)
		{
			ULS.SendTraceTag(1393058u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Adding crawl database: {0} to xml.", crawlStore.Database.Name);
			XmlElement newChild5 = ConvertDatabaseToXmlElement(Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.Crawl, crawlStore.Database, xmlDocument);
			xmlElement8.AppendChild(newChild5);
		}
		foreach (LinksStoreSettings linksStore in topologySettings.CrawlTopology.LinksStores)
		{
			ULS.SendTraceTag(1393059u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Adding link database: {0} to xml.", linksStore.Database.Name);
			XmlElement newChild6 = ConvertDatabaseToXmlElement(Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.Link, linksStore.Database, xmlDocument);
			xmlElement8.AppendChild(newChild6);
		}
		xmlDocument.Save(xmlWriter);
		ULS.SendTraceTag(1393089u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Completed writing topology to xml.");
	}

	internal static XmlDocument LoadXmlDocument(XmlReader xmlReader)
	{
		ULS.SendTraceTag(1393090u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting load xml document.");
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		Stream manifestResourceStream = Assembly.GetExecutingAssembly().GetManifestResourceStream("SearchTopology.xsd");
		if (manifestResourceStream == null)
		{
			throw new ArgumentException("Could not load manifest resource stream SearchTopology.xsd");
		}
		XmlReader schemaDocument = XmlReader.Create(manifestResourceStream);
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		xmlReaderSettings.Schemas.Add("http://schemas.microsoft.com/office/2012/search/topology", schemaDocument);
		XmlReader reader = XmlReader.Create(xmlReader, xmlReaderSettings);
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.Load(reader);
		if (xmlDocument.DocumentElement == null)
		{
			ULS.SendTraceTag(2151946u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Loading XML document failed.");
			throw new ArgumentException("Loading XML document failed.");
		}
		if (xmlDocument.DocumentElement.NamespaceURI != "http://schemas.microsoft.com/office/2012/search/topology" && xmlDocument.DocumentElement.NamespaceURI != "http://schemas.microsoft.com/office/2009/SearchTopology")
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PowerShell_UnsupportedTopologyFileFormat));
		}
		ULS.SendTraceTag(1393091u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Loaded XML document.");
		return xmlDocument;
	}

	internal static void ReadTopologyComponentsFromXml(XmlDocument xmlDocument, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology)
	{
		ULS.SendTraceTag(1393092u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting to read topology components from XML.");
		if (searchTopology == null)
		{
			throw new ArgumentNullException("searchTopology");
		}
		if (searchTopology.Components.Count > 0)
		{
			throw new ArgumentException("Search topology parameter should be empty and cannot have components.");
		}
		if (xmlDocument.DocumentElement == null)
		{
			throw new ImportTopologyException("Imported Xml does not have a DocumentElement.");
		}
		if (xmlDocument.DocumentElement.NamespaceURI != "http://schemas.microsoft.com/office/2012/search/topology")
		{
			throw new ImportTopologyException($"Imported Xml has an invalid namespace URI {xmlDocument.DocumentElement.NamespaceURI}.");
		}
		XmlNodeList elementsByTagName = xmlDocument.GetElementsByTagName("Component");
		foreach (XmlElement item in elementsByTagName)
		{
			Component component = ConvertXmlElementToComponent(item);
			searchTopology.AddComponent(component);
		}
		ULS.SendTraceTag(1393093u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Read topology components from XML completed.");
	}

	internal static void ReadDatabasesFromXml(XmlDocument xmlDocument, Microsoft.Office.Server.Search.Administration.Topology.SearchDatabaseTopologySettings searchDatabaseTopologySettings)
	{
		ULS.SendTraceTag(1393094u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting to read database from XML.");
		XmlNodeList elementsByTagName = xmlDocument.GetElementsByTagName("Database");
		foreach (XmlElement item in elementsByTagName)
		{
			DatabaseSettings databaseSettings = ConvertXmlElementToDatabaseSettings(item);
			string xmlElementValue = GetXmlElementValue(item, "Type");
			if (!Enum.TryParse<Microsoft.Office.Server.Search.Administration.Topology.DatabaseType>(xmlElementValue, ignoreCase: true, out var result))
			{
				throw new ImportTopologyException($"Incorrect database type {xmlElementValue} in the Xml");
			}
			if (Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.Crawl == result)
			{
				searchDatabaseTopologySettings.CrawlDatabaseSettingsList.Add(databaseSettings);
			}
			else if (Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.AnalyticsReporting == result)
			{
				searchDatabaseTopologySettings.AnalyticsReportingDatabaseSettingsList.Add(databaseSettings);
			}
			else if (Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.Link == result)
			{
				searchDatabaseTopologySettings.LinkDatabaseSettingsList.Add(databaseSettings);
			}
			else if (result == Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.Admin)
			{
				if (searchDatabaseTopologySettings.AdminSearchDatabaseSettings != null)
				{
					throw new ImportTopologyException("More than one Admin database in Xml is not supported");
				}
				searchDatabaseTopologySettings.AdminSearchDatabaseSettings = databaseSettings;
			}
			else if (Microsoft.Office.Server.Search.Administration.Topology.DatabaseType.SearchSettings == result)
			{
				if (searchDatabaseTopologySettings.SearchSettingsDatabaseSettings != null)
				{
					throw new ImportTopologyException("More than one search settings database in Xml is not supported");
				}
				searchDatabaseTopologySettings.SearchSettingsDatabaseSettings = databaseSettings;
			}
		}
	}

	internal static void ConvertO14TopologyToO15Topology(TopologySettings topologySettings, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology searchTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchDatabaseTopologySettings searchDatabaseTopologySettings)
	{
		ULS.SendTraceTag(1393095u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting upgrade of topology using topology Xml.");
		AdminTopologySettings adminTopology = topologySettings.AdminTopology;
		AdminComponent component = new AdminComponent(adminTopology.AdminComponentServer);
		searchTopology.AddComponent(component);
		List<CrawlComponentSettings> crawlComponents = topologySettings.CrawlTopology.CrawlComponents;
		foreach (CrawlComponentSettings item in crawlComponents)
		{
			ULS.SendTraceTag(1393096u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Processing crawl component: {0} settings.", item.ComponentId);
			CrawlComponent component2 = new CrawlComponent(item.ServerName);
			searchTopology.AddComponent(component2);
			ContentProcessingComponent component3 = new ContentProcessingComponent(item.ServerName);
			searchTopology.AddComponent(component3);
			AnalyticsProcessingComponent component4 = new AnalyticsProcessingComponent(item.ServerName);
			searchTopology.AddComponent(component4);
		}
		List<QueryPartitionSettings> partitions = topologySettings.QueryTopology.Partitions;
		foreach (QueryPartitionSettings item2 in partitions)
		{
			List<QueryComponentSettings> queryComponents = item2.QueryComponents;
			foreach (QueryComponentSettings item3 in queryComponents)
			{
				ULS.SendTraceTag(1393097u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Processing query component: {0}.", item3.ComponentId);
				QueryProcessingComponent component5 = new QueryProcessingComponent(item3.ServerName);
				searchTopology.AddComponent(component5);
				IndexComponent component6 = new IndexComponent(item3.ServerName, 0u);
				searchTopology.AddComponent(component6);
			}
		}
		if (searchDatabaseTopologySettings != null)
		{
			ULS.SendTraceTag(1393098u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting upgrade of database topology using topology Xml.");
			DatabaseSettings databaseSettings = new DatabaseSettings();
			databaseSettings.CopyFrom(adminTopology.AdminDatabase.ToDatabaseParameters());
			searchDatabaseTopologySettings.AdminSearchDatabaseSettings = databaseSettings;
			List<CrawlStoreSettings> crawlStores = topologySettings.CrawlTopology.CrawlStores;
			foreach (CrawlStoreSettings item4 in crawlStores)
			{
				ULS.SendTraceTag(1393099u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Processing crawl database: {0}.", item4.Database.Name);
				databaseSettings = new DatabaseSettings();
				databaseSettings.CopyFrom(item4.Database.ToDatabaseParameters());
				searchDatabaseTopologySettings.CrawlDatabaseSettingsList.Add(databaseSettings);
			}
			List<PropertyStoreSettings> propertyStores = topologySettings.QueryTopology.PropertyStores;
			foreach (PropertyStoreSettings item5 in propertyStores)
			{
				ULS.SendTraceTag(1393100u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Processing property store database: {0}.", item5.Database.Name);
				databaseSettings = new DatabaseSettings();
				databaseSettings.CopyFrom(item5.Database.ToDatabaseParameters());
				databaseSettings.Name = "AnalyticsReportDB" + Guid.NewGuid();
				searchDatabaseTopologySettings.AnalyticsReportingDatabaseSettingsList.Add(databaseSettings);
				databaseSettings = new DatabaseSettings();
				databaseSettings.CopyFrom(item5.Database.ToDatabaseParameters());
				databaseSettings.Name = "LinkDB" + Guid.NewGuid();
				searchDatabaseTopologySettings.LinkDatabaseSettingsList.Add(databaseSettings);
			}
		}
		ULS.SendTraceTag(1393101u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Topology upgrade using topology Xml completed");
	}

	private static XmlElement ConvertDatabaseToXmlElement(Microsoft.Office.Server.Search.Administration.Topology.DatabaseType databaseType, DatabaseSettings databaseSettings, XmlDocument xmlDocument)
	{
		ULS.SendTraceTag(1393102u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Starting to convert {0} database to xml.", databaseSettings.Name);
		XmlElement xmlElement = xmlDocument.CreateElement("Database");
		XmlElement xmlElement2 = xmlDocument.CreateElement("Type");
		xmlElement2.InnerText = databaseType.ToString();
		xmlElement.AppendChild(xmlElement2);
		XmlElement xmlElement3 = xmlDocument.CreateElement("Name");
		xmlElement3.InnerText = databaseSettings.Name;
		xmlElement.AppendChild(xmlElement3);
		XmlElement xmlElement4 = xmlDocument.CreateElement("Server");
		xmlElement4.InnerText = databaseSettings.Server;
		xmlElement.AppendChild(xmlElement4);
		XmlElement xmlElement5 = xmlDocument.CreateElement("Id");
		xmlElement5.InnerText = databaseSettings.DatabaseId.ToString();
		xmlElement.AppendChild(xmlElement5);
		return xmlElement;
	}

	private static XmlElement ConvertComponentToXmlElement(Component component, XmlDocument xmlDocument)
	{
		ULS.SendTraceTag(1393103u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Starting to convert component with ID {0} to xml.", component.ComponentId);
		XmlElement xmlElement = xmlDocument.CreateElement("Component");
		XmlElement xmlElement2 = xmlDocument.CreateElement("Type");
		xmlElement2.InnerText = component.GetType().Name;
		xmlElement.AppendChild(xmlElement2);
		XmlElement xmlElement3 = xmlDocument.CreateElement("Name");
		xmlElement3.InnerText = component.Name;
		xmlElement.AppendChild(xmlElement3);
		XmlElement xmlElement4 = xmlDocument.CreateElement("Server");
		xmlElement4.InnerText = component.ServerName;
		xmlElement.AppendChild(xmlElement4);
		foreach (KeyValuePair<string, string> property in component.Properties)
		{
			if (!string.IsNullOrWhiteSpace(property.Key) && !string.IsNullOrWhiteSpace(property.Value))
			{
				XmlElement xmlElement5 = xmlDocument.CreateElement("Property");
				xmlElement.AppendChild(xmlElement5);
				XmlElement xmlElement6 = xmlDocument.CreateElement("Key");
				xmlElement6.InnerText = property.Key;
				xmlElement5.AppendChild(xmlElement6);
				XmlElement xmlElement7 = xmlDocument.CreateElement("Value");
				xmlElement7.InnerText = property.Value;
				xmlElement5.AppendChild(xmlElement7);
			}
		}
		return xmlElement;
	}

	private static string GetXmlElementValue(XmlElement xmlElement, string tagName)
	{
		if (xmlElement.GetElementsByTagName(tagName).Count > 0)
		{
			string innerText = xmlElement.GetElementsByTagName(tagName)[0].InnerText;
			if (string.IsNullOrWhiteSpace(innerText))
			{
				throw new ImportTopologyException($"'{tagName}' Xml element contains an empty value in the Search Topology Xml : {xmlElement.InnerXml}");
			}
			return innerText;
		}
		throw new ImportTopologyException($"'{tagName}' Xml element not defined in the Search Topology Xml : {xmlElement.InnerXml}");
	}

	private static Component ConvertXmlElementToComponent(XmlElement elementComponent)
	{
		ULS.SendTraceTag(1393104u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Starting to convert XML '{0}' to component.", elementComponent);
		string xmlElementValue = GetXmlElementValue(elementComponent, "Type");
		string typeName = typeof(Component).Namespace + "." + xmlElementValue;
		Type type = Type.GetType(typeName, throwOnError: true);
		ConstructorInfo constructor = type.GetConstructor(Type.EmptyTypes);
		Component component = (Component)constructor.Invoke(null);
		component.ServerName = GetXmlElementValue(elementComponent, "Server");
		component.Name = GetXmlElementValue(elementComponent, "Name");
		XmlNodeList elementsByTagName = elementComponent.GetElementsByTagName("Property");
		foreach (XmlElement item in elementsByTagName)
		{
			string xmlElementValue2 = GetXmlElementValue(item, "Key");
			string xmlElementValue3 = GetXmlElementValue(item, "Value");
			if (component.Properties.ContainsKey(xmlElementValue2))
			{
				component.Properties[xmlElementValue2] = xmlElementValue3;
			}
			else
			{
				component.Properties.Add(xmlElementValue2, xmlElementValue3);
			}
		}
		return component;
	}

	private static DatabaseSettings ConvertXmlElementToDatabaseSettings(XmlElement elementDatabase)
	{
		ULS.SendTraceTag(1393105u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Starting to convert XML '{0}' to database setting.", elementDatabase);
		DatabaseSettings databaseSettings = new DatabaseSettings();
		databaseSettings.Name = GetXmlElementValue(elementDatabase, "Name");
		databaseSettings.Server = GetXmlElementValue(elementDatabase, "Server");
		databaseSettings.DatabaseId = Guid.Parse(GetXmlElementValue(elementDatabase, "Id"));
		return databaseSettings;
	}
}
