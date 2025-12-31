using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Offlining;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.SharedService;

namespace Microsoft.Office.SharePoint.ClientExtensions;

internal class XmlAdapter
{
	private class EntityEqualityComparer : IEqualityComparer<IEntity>
	{
		public bool Equals(IEntity x, IEntity y)
		{
			return x.Id == y.Id;
		}

		public int GetHashCode(IEntity obj)
		{
			return (int)(obj.Id & 0xFFFFFFFFu);
		}
	}

	private const string PickerNamespace = "http://schemas.microsoft.com/office/infopath/2007/PartnerControls";

	private const string Prefix = "Lobi";

	private const string PickerNodesXPath = "/*/*/Lobi:BDCAssociatedEntity";

	private const string PickerAssociationAttributeName = "AssociationName";

	private const string PickerEntityNameAttributeName = "EntityName";

	private const string PickerEntityNamespaceAttributeName = "EntityNamespace";

	private const string PickerLobSystemInstanceAttributeName = "SystemInstanceName";

	private const string EirXPath = "Lobi:BDCEntity[1]/Lobi:EntityInstanceReference[1]";

	private static XmlAdapter instance;

	private static object sync = new object();

	public static XmlAdapter Instance
	{
		get
		{
			if (instance == null)
			{
				lock (sync)
				{
					if (instance == null)
					{
						instance = new XmlAdapter();
					}
				}
			}
			return instance;
		}
	}

	internal IMetadataCatalog Catalog
	{
		get
		{
			BdcService value = SPFarm.Local.Services.GetValue<BdcService>(string.Empty);
			if (value != null)
			{
				return value.GetDatabaseBackedMetadataCatalog(SPServiceContext.Current);
			}
			throw new InvalidOperationException();
		}
	}

	public string ProcessXmlForCreateWithFields(string xml, string entityNamespace, string entityName, string specificFinderName, string lobSystemInstanceName, out string newEir, out string newHash)
	{
		if (string.IsNullOrEmpty(xml))
		{
			throw new ArgumentNullException("xml");
		}
		if (string.IsNullOrEmpty(entityName))
		{
			throw new ArgumentNullException("entityName");
		}
		if (string.IsNullOrEmpty(entityNamespace))
		{
			throw new ArgumentNullException("entityNamespace");
		}
		if (string.IsNullOrEmpty(specificFinderName))
		{
			throw new ArgumentNullException("specificFinderName");
		}
		if (string.IsNullOrEmpty(lobSystemInstanceName))
		{
			throw new ArgumentNullException("lobSystemInstanceName");
		}
		if (string.IsNullOrEmpty(xml))
		{
			throw new ArgumentNullException("xml");
		}
		string xml2 = xml;
		IEntity entity = Catalog.GetEntity(entityNamespace, entityName);
		ILobSystemInstance lsi = entity.GetLobSystem().GetLobSystemInstances()[lobSystemInstanceName];
		IView creatorView = entity.GetCreatorView(specificFinderName);
		IFieldValueDictionary defaultValues = creatorView.GetDefaultValues();
		AssociationEntityInstancesDictionary associationInfoForCreate = GetAssociationInfoForCreate(StripAndReturnAssociationInfo(ref xml));
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(creatorView.GetXmlSchema())))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlDocument xmlDocument2 = new XmlDocument();
		using (XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(xml)))
		{
			xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument2.Load(xmlTextReader2);
		}
		TimeZoneFixup(xmlDocument2, xmlDocument, toLocal: false);
		xml = xmlDocument2.OuterXml;
		defaultValues.FromXml(xml);
		string eir = entity.CreateWithFields(defaultValues, associationInfoForCreate, lsi).Serialize();
		return ProcessXmlForRead(xml2, eir, out newEir, out newHash);
	}

	public string ProcessXmlForUpdate(string xml, string eir, out string newEir, out string newHash)
	{
		if (string.IsNullOrEmpty(xml))
		{
			throw new ArgumentNullException("xml");
		}
		if (string.IsNullOrEmpty(eir))
		{
			throw new ArgumentNullException("eir");
		}
		string result = xml;
		EntityInstanceReference entityInstanceReference = EntityInstanceReference.Deserialize(eir, Catalog);
		IEntityInstance entityInstance = entityInstanceReference.Materialize();
		IDictionary<IAssociation, IDictionary<IEntity, Pair<string, string>>> dictionary = StripAndReturnAssociationInfo(ref xml);
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(entityInstance.ViewDefinition.GetXmlSchema())))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlDocument xmlDocument2 = new XmlDocument();
		using (XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(xml)))
		{
			xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument2.Load(xmlTextReader2);
		}
		TimeZoneFixup(xmlDocument2, xmlDocument, toLocal: false);
		xml = xmlDocument2.OuterXml;
		entityInstance.FromXml(xml);
		foreach (KeyValuePair<IAssociation, IDictionary<IEntity, Pair<string, string>>> item in dictionary)
		{
			EntityInstanceCollection entityInstanceCollection = new EntityInstanceCollection();
			bool flag = true;
			foreach (KeyValuePair<IEntity, Pair<string, string>> item2 in item.Value)
			{
				if (string.IsNullOrEmpty(item2.Value.Second))
				{
					flag = false;
					Identity associatedInstanceIdentity = entityInstance.GetAssociatedInstanceIdentity(item.Key, item2.Key);
					if (associatedInstanceIdentity != null)
					{
						string key = item2.Key.GetMethodInstances(MethodInstanceType.SpecificFinder)[0].Key;
						ILobSystemInstance lobSystemInstance = item2.Key.GetLobSystem().GetLobSystemInstances()[item2.Value.First];
						entityInstanceCollection.Add(item2.Key.FindSpecific(associatedInstanceIdentity, key, lobSystemInstance, readNow: false));
					}
				}
				else
				{
					entityInstanceCollection.Add(EntityInstanceReference.Deserialize(item2.Value.Second, Catalog).Materialize(readNow: false));
				}
			}
			if (entityInstanceCollection.Count == item.Key.GetSources().Count)
			{
				if (flag)
				{
					entityInstance.Associate(entityInstanceCollection, item.Key);
				}
				else
				{
					entityInstance.Disassociate(entityInstanceCollection, item.Key);
				}
			}
		}
		if (entityInstance is IOfflineEntityInstance offlineEntityInstance && (offlineEntityInstance.SynchronizationStatus == SynchronizationStatus.InConflict || offlineEntityInstance.SynchronizationStatus == SynchronizationStatus.InError))
		{
			offlineEntityInstance.ReplaceChanges();
		}
		else
		{
			entityInstance.Update();
		}
		newEir = new EntityInstanceReference(entityInstance).Serialize();
		newHash = entityInstance.CalculateHashCode().ToString();
		return result;
	}

	public string ProcessXmlForRead(string xml, string eir, out string newEir, out string newHash)
	{
		if (string.IsNullOrEmpty(xml))
		{
			throw new ArgumentNullException("xml");
		}
		if (string.IsNullOrEmpty(eir))
		{
			throw new ArgumentNullException("eir");
		}
		StripAndReturnAssociationInfo(ref xml, strip: false);
		IEntityInstance entityInstance = EntityInstanceReference.Deserialize(eir, Catalog).Materialize();
		string s = entityInstance.ToXml();
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(xml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlDocument xmlDocument2 = new XmlDocument();
		using (XmlTextReader xmlTextReader2 = new XmlTextReader(new StringReader(s)))
		{
			xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument2.Load(xmlTextReader2);
		}
		CopyPickerNodes(xmlDocument2, xmlDocument);
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument2.NameTable);
		xmlNamespaceManager.PushScope();
		xmlNamespaceManager.AddNamespace("Lobi", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
		XmlNodeList xmlNodeList = xmlDocument2.SelectNodes("/*/*/Lobi:BDCAssociatedEntity", xmlNamespaceManager);
		foreach (XmlNode item in xmlNodeList)
		{
			XmlElement xmlElement = (XmlElement)item;
			string attribute = xmlElement.GetAttribute("EntityName", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			string attribute2 = xmlElement.GetAttribute("EntityNamespace", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			IEntity entity = Catalog.GetEntity(attribute2, attribute);
			string attribute3 = xmlElement.GetAttribute("AssociationName", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			if (!entity.GetSourceAssociations().TryGetValue(attribute3, out var value))
			{
				value = entity.GetDestinationAssociations()[attribute3];
			}
			string attribute4 = xmlElement.GetAttribute("SystemInstanceName", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			string innerText = string.Empty;
			Identity associatedInstanceIdentity = entityInstance.GetAssociatedInstanceIdentity(value, entity);
			if (associatedInstanceIdentity != null)
			{
				string key = entity.GetMethodInstances(MethodInstanceType.SpecificFinder)[0].Key;
				ILobSystemInstance lobSystemInstance = entity.GetLobSystem().GetLobSystemInstances()[attribute4];
				innerText = new EntityInstanceReference(entity.FindSpecific(associatedInstanceIdentity, key, lobSystemInstance, readNow: false)).Serialize();
			}
			XmlNode xmlNode2 = item.SelectSingleNode("Lobi:BDCEntity[1]/Lobi:EntityInstanceReference[1]", xmlNamespaceManager);
			if (xmlNode2 != null)
			{
				xmlNode2.InnerText = innerText;
			}
		}
		xmlNamespaceManager.PopScope();
		newEir = new EntityInstanceReference(entityInstance).Serialize();
		newHash = entityInstance.CalculateHashCode().ToString();
		XmlDocument xmlDocument3 = new XmlDocument();
		using (XmlTextReader xmlTextReader3 = new XmlTextReader(new StringReader(entityInstance.ViewDefinition.GetXmlSchema())))
		{
			xmlTextReader3.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument3.Load(xmlTextReader3);
		}
		TimeZoneFixup(xmlDocument2, xmlDocument3, toLocal: true);
		return xmlDocument2.OuterXml;
	}

	private IDictionary<IAssociation, IDictionary<IEntity, Pair<string, string>>> StripAndReturnAssociationInfo(ref string xml)
	{
		return StripAndReturnAssociationInfo(ref xml, strip: true);
	}

	private IDictionary<IAssociation, IDictionary<IEntity, Pair<string, string>>> StripAndReturnAssociationInfo(ref string xml, bool strip)
	{
		IDictionary<IAssociation, IDictionary<IEntity, Pair<string, string>>> dictionary = new Dictionary<IAssociation, IDictionary<IEntity, Pair<string, string>>>();
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(xml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument.NameTable);
		xmlNamespaceManager.PushScope();
		xmlNamespaceManager.AddNamespace("Lobi", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
		XmlNodeList xmlNodeList = xmlDocument.SelectNodes("/*/*/Lobi:BDCAssociatedEntity", xmlNamespaceManager);
		if (strip)
		{
			foreach (XmlNode item in xmlNodeList)
			{
				xmlDocument.DocumentElement.RemoveChild(item.ParentNode);
			}
		}
		foreach (XmlNode item2 in xmlNodeList)
		{
			XmlElement xmlElement = (XmlElement)item2;
			string attribute = xmlElement.GetAttribute("EntityName", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			string attribute2 = xmlElement.GetAttribute("EntityNamespace", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			IEntity entity = Catalog.GetEntity(attribute2, attribute);
			string attribute3 = xmlElement.GetAttribute("AssociationName", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			if (!entity.GetSourceAssociations().TryGetValue(attribute3, out var value))
			{
				value = entity.GetDestinationAssociations()[attribute3];
			}
			string attribute4 = xmlElement.GetAttribute("SystemInstanceName", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
			string t = xmlElement.SelectSingleNode("Lobi:BDCEntity[1]/Lobi:EntityInstanceReference[1]", xmlNamespaceManager)?.InnerText;
			IDictionary<IEntity, Pair<string, string>> value2 = null;
			if (!dictionary.TryGetValue(value, out value2))
			{
				value2 = new Dictionary<IEntity, Pair<string, string>>(new EntityEqualityComparer());
				dictionary.Add(value, value2);
			}
			value2.Add(entity, new Pair<string, string>(attribute4, t));
		}
		xmlNamespaceManager.PopScope();
		if (strip)
		{
			xml = xmlDocument.OuterXml;
		}
		return dictionary;
	}

	private AssociationEntityInstancesDictionary GetAssociationInfoForCreate(IDictionary<IAssociation, IDictionary<IEntity, Pair<string, string>>> associationInformation)
	{
		AssociationEntityInstancesDictionary associationEntityInstancesDictionary = new AssociationEntityInstancesDictionary();
		foreach (IAssociation key in associationInformation.Keys)
		{
			EntityInstanceCollection entityInstanceCollection = new EntityInstanceCollection();
			associationEntityInstancesDictionary.Add(key, entityInstanceCollection);
			foreach (Pair<string, string> value in associationInformation[key].Values)
			{
				if (!string.IsNullOrEmpty(value.Second))
				{
					entityInstanceCollection.Add(EntityInstanceReference.Deserialize(value.Second, Catalog).Materialize(readNow: false));
				}
			}
		}
		IList<IAssociation> list = new List<IAssociation>();
		foreach (IAssociation key2 in associationEntityInstancesDictionary.Keys)
		{
			if (key2.GetSources().Count != associationEntityInstancesDictionary[key2].Count)
			{
				list.Add(key2);
			}
		}
		foreach (IAssociation item in list)
		{
			associationEntityInstancesDictionary.Remove(item);
		}
		return associationEntityInstancesDictionary;
	}

	private static void CopyPickerNodes(XmlDocument bdc, XmlDocument picker)
	{
		if (!CompareNodes(bdc.DocumentElement, picker.DocumentElement))
		{
			throw new InvalidOperationException();
		}
		for (int i = 0; i < bdc.DocumentElement.ChildNodes.Count; i++)
		{
			if (!CompareNodes(picker.DocumentElement.FirstChild, bdc.DocumentElement.ChildNodes[i]))
			{
				bdc.DocumentElement.InsertBefore(bdc.ImportNode(picker.DocumentElement.FirstChild.CloneNode(deep: true), deep: true), bdc.DocumentElement.ChildNodes[i]);
				i--;
			}
			else
			{
				picker.DocumentElement.RemoveChild(picker.DocumentElement.FirstChild);
			}
		}
		foreach (XmlNode childNode in picker.DocumentElement.ChildNodes)
		{
			bdc.DocumentElement.AppendChild(bdc.ImportNode(childNode.CloneNode(deep: true), deep: true));
		}
	}

	private static bool CompareNodes(XmlNode a, XmlNode b)
	{
		if (a.LocalName == b.LocalName)
		{
			return a.NamespaceURI == b.NamespaceURI;
		}
		return false;
	}

	private void TimeZoneFixup(XmlDocument doc, XmlDocument xsd, bool toLocal)
	{
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xsd.NameTable);
		xmlNamespaceManager.PushScope();
		xmlNamespaceManager.AddNamespace("xs", "http://www.w3.org/2001/XMLSchema");
		XmlNodeList xmlNodeList = xsd.SelectNodes("//xs:element[@type='xs:dateTime']", xmlNamespaceManager);
		foreach (XmlNode item in xmlNodeList)
		{
			Queue<XmlNode> queue = new Queue<XmlNode>();
			queue.Enqueue(doc);
			TimeZoneFixupRecursive(item, queue);
			while (queue.Count > 0)
			{
				XmlElement xmlElement = queue.Dequeue() as XmlElement;
				if (!string.IsNullOrEmpty(xmlElement.InnerText))
				{
					DateTime date = XmlConvert.ToDateTime(xmlElement.InnerText, XmlDateTimeSerializationMode.RoundtripKind);
					if (toLocal)
					{
						date = SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime(date);
					}
					else
					{
						date = SPContext.Current.RegionalSettings.TimeZone.LocalTimeToUTC(date);
						date = DateTime.SpecifyKind(date, DateTimeKind.Utc);
					}
					xmlElement.InnerText = XmlConvert.ToString(date, XmlDateTimeSerializationMode.RoundtripKind);
				}
			}
		}
		xmlNamespaceManager.PopScope();
	}

	private void TimeZoneFixupRecursive(XmlNode xsdCurrent, Queue<XmlNode> documentCurrent)
	{
		if (xsdCurrent.NodeType == XmlNodeType.Element && xsdCurrent.LocalName == "element" && xsdCurrent.NamespaceURI == "http://www.w3.org/2001/XMLSchema")
		{
			TimeZoneFixupRecursive(xsdCurrent.ParentNode, documentCurrent);
			int count = documentCurrent.Count;
			for (int i = 0; i < count; i++)
			{
				XmlNode xmlNode = documentCurrent.Dequeue();
				foreach (XmlNode childNode in xmlNode.ChildNodes)
				{
					if (childNode.NodeType == XmlNodeType.Element && childNode.LocalName == xsdCurrent.Attributes["name"].Value)
					{
						documentCurrent.Enqueue(childNode);
					}
				}
			}
		}
		else if (xsdCurrent.NodeType != XmlNodeType.Document)
		{
			TimeZoneFixupRecursive(xsdCurrent.ParentNode, documentCurrent);
		}
	}
}
