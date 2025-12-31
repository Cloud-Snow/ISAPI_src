using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;

internal class ContentTypeExportHelper
{
	internal const string WorkflowAssociationFileName = "workflowassociation.xml";

	internal const string WorkflowAssociationNodeName = "WorkflowAssociation";

	private const string AttributeNameParentWebId = "ParentWebId";

	private const string AttributeNameScope = "Scope";

	private const string AttributeNameNextChildByte = "NextChildByte";

	private const string LookupListMapFile = "LookupListMap.xml";

	internal const string RequirementsFile = "Requirements.xml";

	internal const string RequirementsNamespace = "urn:deployment-requirements-schema";

	private SPContentType contentTypeToExport;

	private ExportHelper exportHelper;

	private SPWeb RootWeb => contentTypeToExport.ParentWeb;

	internal ContentTypeExportHelper(ExportHelper exportHelper, SPContentType contentType)
	{
		this.exportHelper = exportHelper;
		contentTypeToExport = contentType;
	}

	internal string Export()
	{
		return ExportContentTypeWithDependency();
	}

	private string ExportContentTypeWithDependency()
	{
		Policy policy = PolicyHelper.GetPolicy(contentTypeToExport.ParentWeb.Site, contentTypeToExport);
		bool flag = false;
		string xml = null;
		string text = null;
		if (policy != null && !policy.IsLocal)
		{
			xml = policy.Xml.OuterXml;
			PolicyDirtyCollection policyDirtyCollection = PolicyHelper.GetPolicyDirtyCollection(contentTypeToExport.ParentWeb.Site, policy, createIfEmpty: false);
			if (policyDirtyCollection != null)
			{
				text = policyDirtyCollection.Xml.OuterXml;
			}
			flag = PolicyHelper.TempUpdateSiteCollectionPolicyChanges(policy);
		}
		string text2 = Guid.NewGuid().ToString("N") + "sp.cab";
		string result = Path.Combine(exportHelper.TargetFolder, text2);
		SPExportSettings sPExportSettings = new SPExportSettings(new Uri(exportHelper.HubSite.Url), exportHelper.TargetFolder, text2);
		sPExportSettings.ExportMethod = SPExportMethodType.ExportAll;
		sPExportSettings.IncludeSecurity = SPIncludeSecurity.None;
		SPExportObject exportObj = new SPExportObject(contentTypeToExport.ResourceFolder.UniqueId, SPDeploymentObjectType.Folder, contentTypeToExport.ResourceFolder.ParentFolder.UniqueId, SPIncludeDescendants.All);
		sPExportSettings.ExportObjects.Add(exportObj);
		using (SPExport sPExport = new SPExport(sPExportSettings))
		{
			sPExport.Compressing += export_Compressing;
			sPExport.Run();
		}
		if (flag)
		{
			XmlDocument policyXml = CommonUtilities.LoadXml(xml);
			XmlDocument dirtyBagXml = null;
			if (text != null)
			{
				dirtyBagXml = CommonUtilities.LoadXml(text);
			}
			PolicyHelper.UpdateContentType(contentTypeToExport, policyXml, dirtyBagXml);
		}
		return result;
	}

	private void export_Compressing(object sender, SPDeploymentEventArgs e)
	{
		ExportContentType(e.TempDirectoryPath);
	}

	private void ExportContentType(string tempPath)
	{
		string nextManifestName = GetNextManifestName(tempPath);
		Dictionary<Guid, string> lookupListMap = new Dictionary<Guid, string>();
		using (XmlTextWriter xmlTextWriter = new XmlTextWriter(Path.Combine(tempPath, nextManifestName), Encoding.UTF8))
		{
			xmlTextWriter.WriteStartDocument();
			ExportHelper.StartObjectsEnvelope(xmlTextWriter);
			ExportResources(tempPath, xmlTextWriter);
			foreach (SPField field2 in contentTypeToExport.Fields)
			{
				SPField field = RootWeb.Fields[field2.Id];
				ProcessLookupField(field, lookupListMap);
				ExportField(xmlTextWriter, field);
			}
			ExportHelper.StartObjectEnvelope(xmlTextWriter, Guid.NewGuid().ToString(), typeof(SPContentType), RootWeb.ID, RootWeb.ID, "/", "/");
			xmlTextWriter.WriteRaw(FixUpContentType(contentTypeToExport));
			ExportHelper.EndEnvelope(xmlTextWriter);
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndDocument();
			xmlTextWriter.Flush();
		}
		ModifySettingsFile(tempPath, nextManifestName);
		CreateLookupListMap(tempPath, lookupListMap);
		CreateRequirements(tempPath);
		ExportWorkflowAssociation(tempPath);
	}

	private void ExportResources(string tempPath, XmlTextWriter xmlWriter)
	{
		if (!RootWeb.IsMultilingual || RootWeb.RegionalSettings.InstalledLanguages.Count <= 1)
		{
			return;
		}
		List<SPUserResource> allUserResourceValues = GetAllUserResourceValues();
		if (allUserResourceValues.Count <= 0)
		{
			return;
		}
		ModifyRootObjectMap(tempPath);
		ExportHelper.StartObjectEnvelope(xmlWriter, XmlConvert.ToString(RootWeb.ID), typeof(SPWeb), RootWeb.ID, RootWeb.ID, RootWeb.ServerRelativeUrl, RootWeb.ServerRelativeUrl);
		xmlWriter.WriteStartElement("Web");
		xmlWriter.WriteAttributeString("Id", RootWeb.ID.ToString());
		xmlWriter.WriteAttributeString("ParentId", Guid.Empty.ToString());
		xmlWriter.WriteAttributeString("IsRootWeb", XmlConvert.ToString(RootWeb.IsRootWeb));
		xmlWriter.WriteAttributeString("ServerRelativeUrl", RootWeb.ServerRelativeUrl);
		xmlWriter.WriteElementString("Properties", "");
		xmlWriter.WriteStartElement("Resources");
		foreach (SPUserResource item in allUserResourceValues)
		{
			ExportUserResource(xmlWriter, item);
		}
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndElement();
		ExportHelper.EndEnvelope(xmlWriter);
	}

	private void ModifyRootObjectMap(string tempPath)
	{
		string text = Path.Combine(tempPath, "RootObjectMap.xml");
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(text))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlElement xmlElement = xmlDocument.CreateElement("RootObject", "urn:deployment-rootobjectmap-schema");
		xmlElement.SetAttribute("Id", XmlConvert.ToString(RootWeb.ID));
		xmlElement.SetAttribute("Type", "Web");
		xmlElement.SetAttribute("ParentId", XmlConvert.ToString(Guid.Empty));
		xmlElement.SetAttribute("WebUrl", RootWeb.ServerRelativeUrl);
		xmlElement.SetAttribute("Url", RootWeb.ServerRelativeUrl);
		xmlElement.SetAttribute("IsDependency", "false");
		xmlDocument.DocumentElement.AppendChild(xmlElement);
		xmlDocument.Save(text);
	}

	private void ExportUserResource(XmlTextWriter xmlWriter, SPUserResource userResource)
	{
		Dictionary<int, string> userResourceValues = GetUserResourceValues(RootWeb, userResource);
		if (userResourceValues.Count <= 1)
		{
			return;
		}
		xmlWriter.WriteStartElement("Resource");
		xmlWriter.WriteAttributeString("Name", userResource.Name);
		xmlWriter.WriteAttributeString("Type", XmlConvert.ToString((int)userResource.Type));
		foreach (KeyValuePair<int, string> item in userResourceValues)
		{
			if (!item.Value.Equals(contentTypeToExport.Id.ToString()))
			{
				xmlWriter.WriteStartElement("Data");
				xmlWriter.WriteAttributeString("Language", XmlConvert.ToString(item.Key));
				xmlWriter.WriteAttributeString("Dirty", XmlConvert.ToString(0));
				xmlWriter.WriteAttributeString("Value", item.Value);
				xmlWriter.WriteEndElement();
			}
		}
		xmlWriter.WriteEndElement();
	}

	private List<SPUserResource> GetAllUserResourceValues()
	{
		List<SPUserResource> list = new List<SPUserResource>();
		foreach (SPField field in contentTypeToExport.Fields)
		{
			if (ShouldAddUserResource(field.TitleResource))
			{
				list.Add(field.TitleResource);
			}
			if (ShouldAddUserResource(field.DescriptionResource))
			{
				list.Add(field.DescriptionResource);
			}
		}
		if (ShouldAddUserResource(contentTypeToExport.NameResource))
		{
			list.Add(contentTypeToExport.NameResource);
		}
		if (ShouldAddUserResource(contentTypeToExport.DescriptionResource))
		{
			list.Add(contentTypeToExport.DescriptionResource);
		}
		return list;
	}

	private bool ShouldAddUserResource(SPUserResource userResource)
	{
		bool result = false;
		Dictionary<int, string> dictionary = null;
		if (userResource != null && RootWeb.UserResources[userResource.Name] != null)
		{
			dictionary = GetUserResourceValues(RootWeb, userResource);
			if (dictionary.Count > 1)
			{
				result = true;
			}
		}
		return result;
	}

	private static Dictionary<int, string> GetUserResourceValues(SPWeb rootWeb, SPUserResource userResource)
	{
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		SPLanguageCollection installedLanguages = rootWeb.RegionalSettings.InstalledLanguages;
		checked
		{
			string valueForUICulture = userResource.GetValueForUICulture(new CultureInfo((int)rootWeb.Language));
			dictionary.Add((int)rootWeb.Language, valueForUICulture);
			foreach (SPLanguage item in installedLanguages)
			{
				string valueForUICulture2 = userResource.GetValueForUICulture(new CultureInfo(item.LCID));
				if (!string.IsNullOrEmpty(valueForUICulture2) && !valueForUICulture2.Equals(valueForUICulture, StringComparison.Ordinal) && !dictionary.ContainsKey(item.LCID))
				{
					dictionary.Add(item.LCID, valueForUICulture2);
				}
			}
			return dictionary;
		}
	}

	private static string GetNextManifestName(string tempPath)
	{
		ULS.ShipAssertTag(947482743u, ULSCat.msoulscat_OSRV_Taxonomy, !string.IsNullOrEmpty(tempPath));
		DirectoryInfo directoryInfo = new DirectoryInfo(tempPath);
		ULS.ShipAssertTag(947482744u, ULSCat.msoulscat_OSRV_Taxonomy, directoryInfo.Exists);
		FileInfo[] files = directoryInfo.GetFiles("manifest*.xml");
		string result = "manifest.xml";
		int num = files.Length;
		if (num > 0)
		{
			result = string.Format(CultureInfo.InvariantCulture, "manifest{0}.xml", new object[1] { num });
		}
		return result;
	}

	private static void ModifySettingsFile(string tempPath, string extraManifestName)
	{
		string text = Path.Combine(tempPath, "SystemData.xml");
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(text))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlElement xmlElement = xmlDocument.CreateElement("ManifestFile", "urn:deployment-systemdata-schema");
		xmlElement.SetAttribute("Name", extraManifestName);
		XmlNodeList elementsByTagName = xmlDocument.GetElementsByTagName("ManifestFiles");
		elementsByTagName[0].AppendChild(xmlElement);
		using XmlTextWriter w = new XmlTextWriter(text, Encoding.UTF8);
		xmlDocument.Save(w);
	}

	private static void CreateLookupListMap(string tempPath, Dictionary<Guid, string> lookupListMap)
	{
		if (lookupListMap.Count == 0)
		{
			return;
		}
		string filename = Path.Combine(tempPath, "LookupListMap.xml");
		using XmlTextWriter xmlTextWriter = new XmlTextWriter(filename, Encoding.UTF8);
		xmlTextWriter.WriteStartDocument();
		xmlTextWriter.WriteStartElement("LookupLists");
		foreach (KeyValuePair<Guid, string> item in lookupListMap)
		{
			xmlTextWriter.WriteStartElement("LookupList");
			xmlTextWriter.WriteAttributeString("Id", item.Key.ToString());
			xmlTextWriter.WriteAttributeString("Url", item.Value);
			xmlTextWriter.WriteAttributeString("Included", XmlConvert.ToString(value: false));
			xmlTextWriter.WriteStartElement("LookupItems");
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.WriteEndDocument();
	}

	private static string FixUpContentType(SPContentType contentType)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(contentType.SchemaXmlWithResourceTokens)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("ParentWebId");
		xmlAttribute.Value = contentType.ParentWeb.ID.ToString("D");
		xmlDocument.DocumentElement.SetAttributeNode(xmlAttribute);
		XmlAttribute xmlAttribute2 = xmlDocument.CreateAttribute("Scope");
		xmlAttribute2.Value = contentType.Scope;
		xmlDocument.DocumentElement.SetAttributeNode(xmlAttribute2);
		XmlAttribute xmlAttribute3 = xmlDocument.CreateAttribute("NextChildByte");
		xmlAttribute3.Value = "0";
		xmlDocument.DocumentElement.SetAttributeNode(xmlAttribute3);
		XmlNodeList elementsByTagName = xmlDocument.DocumentElement.GetElementsByTagName("XmlDocument");
		foreach (XmlNode item in elementsByTagName)
		{
			XmlAttribute xmlAttribute4 = item.Attributes["NamespaceURI"];
			if (xmlAttribute4 != null && xmlAttribute4.Value != null && xmlAttribute4.Value.Equals("Microsoft.SharePoint.Taxonomy.ContentTypeSync", StringComparison.Ordinal))
			{
				item.ParentNode.RemoveChild(item);
				break;
			}
		}
		XmlElement xmlElement = xmlDocument.CreateElement("EventReceivers", "urn:deployment-manifest-schema");
		foreach (SPEventReceiverDefinition eventReceiver in contentType.EventReceivers)
		{
			XmlElement xmlElement2 = xmlDocument.CreateElement("EventReceiver", "urn:deployment-manifest-schema");
			xmlElement2.SetAttribute("Id", eventReceiver.Id.ToString());
			xmlElement2.SetAttribute("Name", eventReceiver.Name);
			xmlElement2.SetAttribute("WebId", eventReceiver.WebId.ToString());
			xmlElement2.SetAttribute("HostId", eventReceiver.HostId.ToString());
			xmlElement2.SetAttribute("HostType", eventReceiver.HostType.ToString());
			xmlElement2.SetAttribute("Synchronization", eventReceiver.Synchronization.ToString());
			xmlElement2.SetAttribute("Type", eventReceiver.Type.ToString());
			xmlElement2.SetAttribute("SequenceNumber", eventReceiver.SequenceNumber.ToString(CultureInfo.InvariantCulture));
			xmlElement2.SetAttribute("Url", eventReceiver.Url);
			xmlElement2.SetAttribute("Assembly", eventReceiver.Assembly);
			xmlElement2.SetAttribute("Class", eventReceiver.Class);
			xmlElement2.SetAttribute("Data", eventReceiver.Data);
			xmlElement2.SetAttribute("Filter", eventReceiver.Filter);
			xmlElement2.SetAttribute("Credential", eventReceiver.Credential.ToString(CultureInfo.InvariantCulture));
			xmlElement.AppendChild(xmlElement2);
		}
		xmlDocument.DocumentElement.AppendChild(xmlElement);
		return xmlDocument.InnerXml;
	}

	private void ProcessLookupField(SPField field, Dictionary<Guid, string> lookupListMap)
	{
		if (!(field is SPFieldLookup { LookupList: var lookupList }))
		{
			return;
		}
		Guid guid = Guid.Empty;
		if (!string.IsNullOrEmpty(lookupList))
		{
			try
			{
				guid = new Guid(lookupList);
			}
			catch (FormatException)
			{
				guid = Guid.Empty;
			}
		}
		if (guid != Guid.Empty && !lookupListMap.ContainsKey(guid))
		{
			SPList sPList = exportHelper.HubSite.RootWeb.Lists[guid];
			lookupListMap[guid] = sPList.RootFolder.ServerRelativeUrl;
		}
	}

	private void ExportField(XmlTextWriter writer, SPField field)
	{
		SPSite hubSite = exportHelper.HubSite;
		ExportHelper.StartObjectEnvelope(writer, XmlConvert.ToString(field.Id), typeof(SPField), hubSite.RootWeb.ID, hubSite.RootWeb.ID, "/", "/");
		StartFieldTemplateEnvelope(writer, field.Id, hubSite.RootWeb.ID, hubSite.ServerRelativeUrl, field.InternalName, field.Scope, field.Description, exportHelper.Proxy.IsContentTypePushdownEnabled);
		writer.WriteRaw(field.SchemaXmlWithResourceTokens);
		ExportHelper.EndEnvelope(writer);
		ExportHelper.EndEnvelope(writer);
	}

	private static void StartFieldTemplateEnvelope(XmlTextWriter writer, Guid fieldId, Guid parentWebId, string scope, string internalName, string group, string description, bool pushChangesToList)
	{
		writer.WriteStartElement("FieldTemplate");
		writer.WriteAttributeString("Id", fieldId.ToString());
		writer.WriteAttributeString("ParentWebId", parentWebId.ToString());
		writer.WriteAttributeString("Scope", scope);
		writer.WriteAttributeString("Name", internalName);
		writer.WriteAttributeString("Group", group);
		writer.WriteAttributeString("Description", description);
		writer.WriteAttributeString("PushChangesToList", XmlConvert.ToString(pushChangesToList));
	}

	private void ExportWorkflowAssociation(string tempPath)
	{
		if (contentTypeToExport.WorkflowAssociations.Count <= 0)
		{
			return;
		}
		string filename = Path.Combine(tempPath, "workflowassociation.xml");
		using XmlTextWriter xmlTextWriter = new XmlTextWriter(filename, Encoding.UTF8);
		xmlTextWriter.WriteStartDocument();
		xmlTextWriter.WriteStartElement("WorkflowAssociations");
		foreach (SPWorkflowAssociation workflowAssociation in contentTypeToExport.WorkflowAssociations)
		{
			xmlTextWriter.WriteStartElement("WorkflowAssociation");
			xmlTextWriter.WriteRaw(workflowAssociation.ExportToXml());
			xmlTextWriter.WriteEndElement();
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.WriteEndDocument();
		xmlTextWriter.Flush();
	}

	private void CreateRequirements(string tempPath)
	{
		Dictionary<string, RequirementObject> requirements = GetRequirements();
		if (requirements.Count <= 0)
		{
			return;
		}
		string filename = Path.Combine(tempPath, "Requirements.xml");
		using XmlTextWriter xmlTextWriter = new XmlTextWriter(filename, Encoding.UTF8);
		xmlTextWriter.Indentation = 4;
		xmlTextWriter.Formatting = Formatting.Indented;
		xmlTextWriter.WriteStartDocument();
		xmlTextWriter.WriteStartElement("Requirements", "urn:deployment-requirements-schema");
		foreach (RequirementObject value in requirements.Values)
		{
			xmlTextWriter.WriteStartElement("Requirement");
			xmlTextWriter.WriteAttributeString("Type", "FeatureDefinition");
			xmlTextWriter.WriteAttributeString("Id", value.Id);
			xmlTextWriter.WriteAttributeString("Name", value.Name);
			xmlTextWriter.WriteAttributeString("Data", value.Data);
			xmlTextWriter.WriteEndElement();
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.WriteEndDocument();
	}

	private Dictionary<string, RequirementObject> GetRequirements()
	{
		Dictionary<string, RequirementObject> dictionary = new Dictionary<string, RequirementObject>();
		SPContentType parent = contentTypeToExport.Parent;
		while (parent != null && parent.Id != SPBuiltInContentTypeId.System)
		{
			Guid featureId = parent.FeatureId;
			if (featureId != Guid.Empty)
			{
				RequirementObject requirementObject = CreateRequirementObject(featureId);
				if (requirementObject != null && !dictionary.ContainsKey(requirementObject.Id))
				{
					dictionary[requirementObject.Id] = requirementObject;
				}
			}
			parent = parent.Parent;
		}
		return dictionary;
	}

	private static RequirementObject CreateRequirementObject(Guid featureId)
	{
		RequirementObject result = null;
		SPFeatureDefinition sPFeatureDefinition = null;
		try
		{
			sPFeatureDefinition = SPFarm.Local.FeatureDefinitions[featureId];
		}
		catch (ArgumentException)
		{
		}
		catch (IndexOutOfRangeException)
		{
		}
		if (sPFeatureDefinition != null)
		{
			string text = sPFeatureDefinition.RootDirectory;
			int num = checked(text.LastIndexOf("\\", StringComparison.OrdinalIgnoreCase) + 1);
			if (num >= 0)
			{
				text = text.Substring(num);
			}
			result = new RequirementObject(featureId.ToString(), text, sPFeatureDefinition.Version.ToString(4));
		}
		return result;
	}
}
