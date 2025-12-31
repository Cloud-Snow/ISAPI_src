using System;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Data.Edm;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.OData;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class ODataEntryContentNotificationParser : NotificationParser
{
	private const string ContentTypeHeader = "Content-Type";

	private const string DataServiceVersionHeader = "DataServiceVersion";

	private const string AtomContentType = "application/atom+xml";

	private const string DefaultDataServiceVersion = "2.0";

	private byte[] inlineEntityInstanceContent;

	private byte[] notificationMetadata;

	private IEntityInstance entityInstance;

	public override Identity ChangedItemIdentity => (ChangedEntityInstance != null) ? ChangedEntityInstance.GetIdentity() : null;

	public override IEntityInstance ChangedEntityInstance
	{
		get
		{
			if (entityInstance == null)
			{
				entityInstance = ComputeChangedEntityInstance();
			}
			return entityInstance;
		}
	}

	internal ODataEntryContentNotificationParser()
	{
	}

	private IEntityInstance ComputeChangedEntityInstance()
	{
		ULS.SendTraceTag(1343704u, ULSCat.msoulscat_WSS_BusinessData, ULSTraceLevel.Verbose, "Start {0}.GetChangedEntityInstance", GetType().ToString());
		byte[] notificationMessageInlineContent = GetNotificationMessageInlineContent();
		using MemoryResponseMessage memoryResponseMessage = new MemoryResponseMessage(notificationMessageInlineContent);
		string requestHeaderWithDefault = GetRequestHeaderWithDefault("DataServiceVersion", "2.0");
		memoryResponseMessage.SetHeader("DataServiceVersion", requestHeaderWithDefault);
		string requestHeaderWithDefault2 = GetRequestHeaderWithDefault("Content-Type", "application/atom+xml");
		memoryResponseMessage.SetHeader("Content-Type", requestHeaderWithDefault2);
		IEdmModel edmModel = null;
		try
		{
			edmModel = GetMetadataProvider(base.LobSystemInstance.GetLobSystem());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2410049u, ULSCat.msoulscat_WSS_BusinessData, ULSTraceLevel.Medium, "Getting MetadataProvider failed. Ignoring and proceeding without it. Exception = " + ex.ToString());
		}
		IParameter specificFinderReturnParameter = GetSpecificFinderReturnParameter(base.Entity);
		bool convertToBdcTypes = edmModel == null;
		object adapterObject = ODataLibHelper.ReadODataEntry(memoryResponseMessage, specificFinderReturnParameter, edmModel, convertToBdcTypes);
		ULS.SendTraceTag(1343706u, ULSCat.msoulscat_WSS_BusinessData, ULSTraceLevel.Verbose, "Fetched AdapterObject");
		IMethodInstance specificFinderMethodInstance = GetSpecificFinderMethodInstance(base.Entity);
		return new AbstractEntityInstance(specificFinderMethodInstance, adapterObject, base.LobSystemInstance);
	}

	private byte[] GetNotificationMessageInlineContent()
	{
		if (inlineEntityInstanceContent == null || notificationMetadata == null)
		{
			SplitNotificationByEntities(out notificationMetadata, out inlineEntityInstanceContent);
		}
		return inlineEntityInstanceContent;
	}

	private IParameter GetSpecificFinderReturnParameter(IEntity entity)
	{
		IMethodInstance specificFinderMethodInstance = GetSpecificFinderMethodInstance(entity);
		IMethod method = specificFinderMethodInstance.GetMethod();
		IParameter parameter = null;
		foreach (IParameter parameter2 in method.GetParameters())
		{
			if (parameter2.Direction == DirectionType.Return)
			{
				parameter = parameter2;
				break;
			}
		}
		if (parameter == null)
		{
			ULS.SendTraceTag(1454539u, ULSCat.msoulscat_WSS_BusinessData, ULSTraceLevel.High, "ReturnParameter not found on SpecificFinder - {0}", method.Name);
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs10"), specificFinderMethodInstance, "ReturnParameter", ExceptionHelper.Instance);
		}
		return parameter;
	}

	private IMethodInstance GetSpecificFinderMethodInstance(IEntity entity)
	{
		INamedPropertyDictionary properties = entity.GetProperties();
		object value = null;
		IMethodInstance methodInstance = null;
		if (properties.TryGetValue("NotificationDataFormatSpecificFinder", out value))
		{
			string name = (string)value;
			methodInstance = entity.GetMethodInstance(name, MethodInstanceType.SpecificFinder);
		}
		if (methodInstance == null)
		{
			methodInstance = EntityCommon.Instance.GetDefaultSpecificFinderMethodInstance(entity);
		}
		return methodInstance;
	}

	private string GetRequestHeaderWithDefault(string headerName, string @default)
	{
		string text = null;
		if (base.NotificationHeaders != null)
		{
			text = base.NotificationHeaders.Get(headerName);
		}
		if (text == null)
		{
			text = @default;
		}
		return text;
	}

	private IEdmModel GetMetadataProvider(ILobSystem lobSystem)
	{
		Uri oDataMetadataUri = ODataConnectionFactory.GetODataMetadataUri(lobSystem);
		return ODataMetadataCache.Instance.GetODataMetadata(oDataMetadataUri, lobSystem);
	}

	private void SplitNotificationByEntities(out byte[] notificationEntityMessage, out byte[] dataEntityMessage)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using MemoryStream input = new MemoryStream(base.NotificationMessage, writable: false);
		using XmlReader reader = XmlReader.Create(input);
		xmlDocument.Load(reader);
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlDocument.NameTable);
		xmlNamespaceManager.AddNamespace("a", "http://www.w3.org/2005/Atom");
		xmlNamespaceManager.AddNamespace("m", "http://schemas.microsoft.com/ado/2007/08/dataservices/metadata");
		XmlNode xmlNode = xmlDocument.SelectSingleNode("/a:entry/a:link/m:inline/a:entry", xmlNamespaceManager);
		if (xmlNode == null)
		{
			ULS.SendTraceTag(1857423u, ULSCat.msoulscat_WSS_BusinessData, ULSTraceLevel.High, "Notification Message is in bad fromat");
			throw new InvalidOperationException(SPResource.GetString("InvalidNotificationFormat"));
		}
		dataEntityMessage = GetBytes(xmlNode);
		xmlDocument.DocumentElement.RemoveChild(xmlNode.ParentNode.ParentNode);
		notificationEntityMessage = GetBytes(xmlDocument.DocumentElement);
	}

	private byte[] GetBytes(XmlNode node)
	{
		using MemoryStream memoryStream = new MemoryStream();
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.Encoding = Encoding.UTF8;
		using (XmlWriter xmlWriter = XmlWriter.Create(memoryStream, xmlWriterSettings))
		{
			node.WriteTo(xmlWriter);
			xmlWriter.Flush();
		}
		return memoryStream.ToArray();
	}
}
