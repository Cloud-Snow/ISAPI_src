using System;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Provides a limited set of Web Part operations that can be performed in our object model scenarios when there is no HttpContext and no Page object is instantiated.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ClientCallableType(Name = "LimitedWebPartManager", ServerTypeId = "{ac641ade-62df-49c9-af8e-abda6278e920}", SampleUrl = "{apiroot}/web/getfilebyserverrelativeurl({FileRelativeUrl})/GetLimitedWebPartManager({PersonalizationScopeId})")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPLimitedWebPartManager : IDisposable
{
	private SPWebPartManager m_manager;

	private SPLimitedWebPartCollection m_webParts;

	private SPWebPartDefinitionCollection m_webPartDefs;

	private bool m_disposed;

	private SPWeb m_web;

	internal SPWebPartManager WebPartManager
	{
		get
		{
			if (m_manager == null)
			{
				throw new SPException(SPResource.GetString("InvalidWebPartManager"));
			}
			m_manager.ThrowIfManagerIsInvalid();
			return m_manager;
		}
	}

	/// <summary>Gets the current personalization scope of the WebPartPage.</summary>
	[ClientCallable]
	public PersonalizationScope Scope => WebPartManager.Scope;

	/// <summary>Gets the collection of all dynamic Web Parts on the WebPartPage.</summary>
	public SPLimitedWebPartCollection WebParts
	{
		get
		{
			if (m_webParts == null)
			{
				m_webParts = new SPLimitedWebPartCollection(this);
			}
			return m_webParts;
		}
	}

	[ClientCallable(Name = "WebParts")]
	internal SPWebPartDefinitionCollection WebParts_Client
	{
		get
		{
			if (m_webPartDefs == null)
			{
				m_webPartDefs = new SPWebPartDefinitionCollection(WebParts);
			}
			return m_webPartDefs;
		}
	}

	/// <summary>Gets the web that this WebPartPage is stored in.</summary>
	public SPWeb Web
	{
		get
		{
			if (m_web == null)
			{
				m_web = WebPartManager.Web;
			}
			return m_web;
		}
	}

	/// <summary>Gets the server-relative URL of the WebPartPage.</summary>
	public string ServerRelativeUrl => WebPartManager.ServerRelativeUrl;

	/// <summary>Gets a collection SPWebPartConnection.</summary>
	public SPWebPartConnectionCollection SPWebPartConnections => WebPartManager.SPDynamicConnections;

	/// <summary>Gets the Boolean value for HasPersonalizedParts.</summary>
	[ClientCallable]
	public bool HasPersonalizedParts => WebPartManager.HasPersonalizedParts;

	internal SPLimitedWebPartManager(SPWebPartManager manager)
	{
		if (manager == null)
		{
			throw new ArgumentNullException("manager");
		}
		manager.ThrowIfManagerIsInvalid();
		m_manager = manager;
		m_disposed = false;
		if (!SPFarm.Joined || SPWebServiceInstance.LocalContent == null || SPWebServiceInstance.LocalContent.Status != SPObjectStatus.Online)
		{
			manager.DisableSafeControlsCheck = true;
		}
	}

	/// <summary>Releases all unmanaged resources used by the SPLimitedWebPartManager object.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		if (!m_disposed)
		{
			if (m_manager != null)
			{
				m_manager.Dispose();
			}
			m_webParts = null;
			m_webPartDefs = null;
			m_manager = null;
			m_disposed = true;
		}
	}

	/// <summary>Gets the Web Part's Web Part Zone.</summary>
	/// <param name="webPart"></param>
	public string GetZoneID(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		return WebPartManager.GetZoneID(webPart);
	}

	/// <summary>Gets the unique identifier set by the Web Part Framework when a Web Part is added to a Web Part Zone.</summary>
	/// <param name="webPart"></param>
	public Guid GetStorageKey(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		return WebPartManager.GetStorageKey(webPart);
	}

	/// <summary>Adds a dynamic Web Part to the WebPartPage.</summary>
	/// <param name="webPart"></param>
	/// <param name="zoneId"></param>
	/// <param name="zoneIndex"></param>
	public void AddWebPart(System.Web.UI.WebControls.WebParts.WebPart webPart, string zoneId, int zoneIndex)
	{
		AddWebPartInternal(webPart, zoneId, zoneIndex, throwIfLocked: false);
	}

	[ClientCallableMethod(Name = "AddWebPart", ReturnObjectIdentity = true, ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	internal SPWebPartDefinition AddWebPart_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] System.Web.UI.WebControls.WebParts.WebPart webPart, [ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 64)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string zoneId, [ClientCallableConstraint(Type = ClientCallableConstraintType.MinValue, Value = 0)] int zoneIndex)
	{
		Guid id = AddWebPartInternal(webPart, zoneId, zoneIndex, throwIfLocked: false);
		return new SPWebPartDefinition(id, webPart, this);
	}

	internal Guid AddWebPartInternal(System.Web.UI.WebControls.WebParts.WebPart webPart, string zoneId, int zoneIndex, bool throwIfLocked)
	{
		if (webPart == null)
		{
			throw new ArgumentNullException("webPart");
		}
		if (zoneIndex < 0)
		{
			throw new ArgumentOutOfRangeException("zoneIndex");
		}
		SPSupersetWebPart superset = new SPSupersetWebPart(webPart, zoneId, zoneIndex);
		return WebPartManager.AddWebPartInternal(superset, throwIfLocked);
	}

	internal Guid AddWebPartInternal(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		return AddWebPartInternal(webPart, throwIfLocked: true);
	}

	internal Guid AddWebPartInternal(System.Web.UI.WebControls.WebParts.WebPart webPart, bool throwIfLocked)
	{
		if (webPart == null)
		{
			throw new ArgumentNullException("webPart");
		}
		SPSupersetWebPart superset = new SPSupersetWebPart(webPart);
		return WebPartManager.AddWebPartInternal(superset, throwIfLocked);
	}

	internal void OnWebPartAdding(WebPartEventArgs eventArgs)
	{
	}

	internal void OnWebPartAdded(WebPartEventArgs eventArgs)
	{
		WebParts.Add(eventArgs.WebPart);
	}

	/// <summary>Closes a dynamic Web Part in such a way that it is not rendered on the WebPartPage, but it can be reopened by calling OpenWebPart.</summary>
	/// <param name="webPart"></param>
	public void CloseWebPart(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		WebPartManager.SetIsClosed(webPart, isClosed: true, validate: true);
	}

	/// <summary>Opens a dynamic Web Part that was previously closed by CloseWebPart so it renders on the WebPartPage.</summary>
	/// <param name="webPart"></param>
	public void OpenWebPart(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		WebPartManager.SetIsClosed(webPart, isClosed: false, validate: true);
	}

	/// <summary>Deletes a dynamic Web Part from the WebPartPage.</summary>
	/// <param name="webPart"></param>
	public void DeleteWebPart(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		WebPartManager.DeleteWebPartInternal(webPart);
	}

	internal void OnWebPartDeleting(WebPartCancelEventArgs cancelEventArgs)
	{
	}

	internal void OnWebPartDeleted(WebPartEventArgs eventArgs)
	{
		WebParts.Remove(eventArgs.WebPart);
	}

	/// <summary>Reset personalization state for a particular dynamic Web Part on the WebPartPage.</summary>
	/// <param name="webPart"></param>
	public void ResetPersonalizationState(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ResetPersonalizationState(webPart);
	}

	public void ResetAllPersonalizationState()
	{
		WebPartManager.ResetAllPersonalizationState();
	}

	/// <summary>Serializes the specified Web Part into an XmlWriter as a *.dwp or *.webpart file.</summary>
	/// <param name="webPart"></param>
	/// <param name="writer"></param>
	public void ExportWebPart(System.Web.UI.WebControls.WebParts.WebPart webPart, XmlWriter writer)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		if ((Scope == PersonalizationScope.Shared && !WebPartManager.CustomizationMode) || (Scope == PersonalizationScope.User && !WebPartManager.PersonalizationMode))
		{
			throw new WebPartPageUserException(WebPartPageResource.GetString("AccessDenied"));
		}
		if (EffectiveWebPartType.SharePoint == SPWebPartManager.GetEffectiveWebPartType(webPart.GetType(), SerializationTarget.Export))
		{
			string webPartXml = WebPartManager.GetWebPartXml(webPart, shouldUTF8Encode: true);
			using StringReader input = new StringReader(webPartXml);
			if (writer != null)
			{
				writer.WriteStartDocument();
				XmlTextReader xmlTextReader = new XmlTextReader(input);
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlTextReader.MoveToContent();
				while (!xmlTextReader.EOF)
				{
					writer.WriteNode(xmlTextReader, defattr: false);
					xmlTextReader.Read();
				}
			}
			return;
		}
		WebPartManager.ExportWebPartInternal(webPart, writer);
	}

	/// <summary>Imports an XML description file (*.dwp or *.webpart) that contains state and property data for a Web Part, and applies the data to the Web Part.</summary>
	/// <param name="reader"></param>
	/// <param name="errorMessage"></param>
	[ClientCallableExceptionConstraint(FixedId = "Microsoft.SharePoint.WebPartPages.WebPartPageUserException$0", ErrorType = typeof(WebPartPageUserException), Condition = "The provided Web Part markup is not in the .dwp or .webpart format.")]
	public System.Web.UI.WebControls.WebParts.WebPart ImportWebPart(XmlReader reader, out string errorMessage)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		return WebPartManager.ImportWebPart(reader, out errorMessage);
	}

	[ClientCallableExceptionConstraint(FixedId = "Microsoft.SharePoint.WebPartPages.WebPartPageUserException$0", ErrorType = typeof(WebPartPageUserException), Condition = "The provided Web Part markup is not in the .dwp or .webpart format.")]
	[ClientCallableMethod(Name = "ImportWebPart", ReturnObjectIdentity = true)]
	internal SPWebPartDefinition ImportWebPart_Client([ClientCallableConstraint(FixedId = "validxml", Type = ClientCallableConstraintType.Custom, Value = "It MUST be valid XML in the .dwp or .webpart format.")][ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)][ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string webPartXml)
	{
		XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(webPartXml));
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		string errorMessage;
		System.Web.UI.WebControls.WebParts.WebPart webPart = ImportWebPart(xmlTextReader, out errorMessage);
		if (webPart == null)
		{
			throw new SPException(errorMessage);
		}
		Guid storageKey = GetStorageKey(webPart);
		return new SPWebPartDefinition(storageKey, webPart, this);
	}

	/// <summary>Moves a Web Part from one Web Part Zone to another, or can be used to change the relative ordering of a Web Part within a Zone.</summary>
	/// <param name="webPart"></param>
	/// <param name="zoneID"></param>
	/// <param name="zoneIndex"></param>
	public void MoveWebPart(System.Web.UI.WebControls.WebParts.WebPart webPart, string zoneID, int zoneIndex)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		if (zoneID == null)
		{
			throw new ArgumentNullException("zoneID");
		}
		if (zoneIndex < 0)
		{
			throw new ArgumentOutOfRangeException("zoneIndex");
		}
		WebPartManager.SetZoneID(webPart, zoneID, validate: true);
		WebPartManager.SetZoneIndex(webPart, zoneIndex);
	}

	/// <summary>Saves the current state of the specified Web Part.</summary>
	/// <param name="webPart"></param>
	public void SaveChanges(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		Guid storageKey = WebPartManager.GetStorageKey(webPart);
		WebPartManager.SaveChanges(storageKey);
	}

	/// <summary>Invalidates cached data.</summary>
	/// <param name="webPart"></param>
	/// <param name="storage"></param>
	public void CacheInvalidate(System.Web.UI.WebControls.WebParts.WebPart webPart, Storage storage)
	{
		Guid storageKey = WebPartManager.GetStorageKey(webPart);
		WebPartManager.CacheWriteInternal(storageKey, null, storage, omCall: true);
	}

	/// <summary>Gets a collection of ProviderConnectionPoint.</summary>
	/// <param name="webPart"></param>
	public ProviderConnectionPointCollection GetProviderConnectionPoints(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		return WebPartManager.GetProviderConnectionPoints(webPart);
	}

	/// <summary>Gets a collection of ConsumerConnectionPoint.</summary>
	/// <param name="webPart"></param>
	public ConsumerConnectionPointCollection GetConsumerConnectionPoints(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		return WebPartManager.GetConsumerConnectionPoints(webPart);
	}

	/// <param name="provider"></param>
	/// <param name="providerConnectionPoint"></param>
	/// <param name="consumer"></param>
	/// <param name="consumerConnectionPoint"></param>
	public SPWebPartConnection SPConnectWebParts(System.Web.UI.WebControls.WebParts.WebPart provider, ProviderConnectionPoint providerConnectionPoint, System.Web.UI.WebControls.WebParts.WebPart consumer, ConsumerConnectionPoint consumerConnectionPoint)
	{
		return SPConnectWebParts(provider, providerConnectionPoint, consumer, consumerConnectionPoint, null);
	}

	/// <param name="provider"></param>
	/// <param name="providerConnectionPoint"></param>
	/// <param name="consumer"></param>
	/// <param name="consumerConnectionPoint"></param>
	/// <param name="transformer"></param>
	public SPWebPartConnection SPConnectWebParts(System.Web.UI.WebControls.WebParts.WebPart provider, ProviderConnectionPoint providerConnectionPoint, System.Web.UI.WebControls.WebParts.WebPart consumer, ConsumerConnectionPoint consumerConnectionPoint, WebPartTransformer transformer)
	{
		WebPartManager.ThrowIfNotOnPage(provider);
		WebPartManager.ThrowIfNotOnPage(consumer);
		SPWebPartConnection sPWebPartConnection = WebPartManager.SPConnectWebParts(provider, providerConnectionPoint, consumer, consumerConnectionPoint, transformer);
		SaveChanges(sPWebPartConnection.StorageWebPart);
		return sPWebPartConnection;
	}

	/// <summary>Disconnect two connected Web Parts.</summary>
	/// <param name="spConnection"></param>
	public void SPDisconnectWebParts(SPWebPartConnection spConnection)
	{
		WebPartManager.SPDisconnectWebParts(spConnection);
		SaveChanges(spConnection.StorageWebPart);
	}

	internal bool SupportsMobileRendering(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		return WebPartManager.HasMobileRenderingAdapter(webPart);
	}

	internal string GetDisplayTitleInMobilePage(System.Web.UI.WebControls.WebParts.WebPart webPart, bool includeClosedWebParts)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		return WebPartManager.GetDisplayTitleInMobilePage(webPart, includeClosedWebParts);
	}

	internal void CloseWebPartInMobilePage(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		WebPartManager.SetMobileIsClosed(webPart, isClosed: true);
	}

	internal void OpenWebPartInMobilePage(System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		WebPartManager.SetMobileIsClosed(webPart, isClosed: false);
	}

	internal void MoveWebPartInMobilePage(System.Web.UI.WebControls.WebParts.WebPart webPart, uint zoneIndex)
	{
		WebPartManager.ThrowIfNotOnPage(webPart);
		WebPartManager.SetMobileZoneIndex(webPart, zoneIndex);
	}
}
