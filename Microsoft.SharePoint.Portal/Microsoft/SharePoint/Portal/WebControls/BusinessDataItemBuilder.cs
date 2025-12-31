using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:EntityInstanceBuilder")]
public sealed class BusinessDataItemBuilder : Microsoft.SharePoint.WebPartPages.WebPart, IEntityInstanceProvider, IDesignTimeHtmlProvider
{
	private ILobSystemInstance lobSystemInstance;

	private IEntity entity;

	private MessagePanel messagePanel;

	private object[] identifierValues;

	private IEntityInstance entityInstance;

	private bool? hasTimeBombExpired;

	private bool HasTimeBombExpired
	{
		get
		{
			if (!hasTimeBombExpired.HasValue)
			{
				hasTimeBombExpired = BdcUtility.HasTimeBombDetonatedForBdcWebParts();
			}
			return hasTimeBombExpired.Value;
		}
	}

	private object[] IdentifierValues
	{
		get
		{
			if (identifierValues == null)
			{
				if (HasTimeBombExpired)
				{
					string message = WCUtil.Text(htmlEncode: false, LocStringId.MultiPage_TrialExpired_Text);
					throw new InvalidOperationException(message);
				}
				if (entity.GetMethodInstances(MethodInstanceType.SpecificFinder).Count <= 0)
				{
					string message2 = WCUtil.Text(false, LocStringId.BDCItemBuilder_EntityHasNoSpecificFinder, entity.Name);
					throw new InvalidOperationException(message2);
				}
				identifierValues = new object[entity.GetIdentifierCount()];
				int num = 0;
				Dictionary<string, IIdentifier> dictionary = new Dictionary<string, IIdentifier>();
				foreach (IIdentifier identifier2 in entity.GetIdentifiers())
				{
					dictionary.Add(identifier2.Name, identifier2);
				}
				if (Page != null)
				{
					foreach (string key in dictionary.Keys)
					{
						string text = SPRequestParameterUtility.TryGetValue<string>(Page.Request, key, SPRequestParameterSource.QueryStringValues, 0);
						if (text != null)
						{
							IIdentifier identifier = dictionary[key];
							identifierValues[identifier.OrdinalNumber] = text;
						}
					}
				}
				if (num < identifierValues.Length)
				{
					string text2 = null;
					if (Page != null)
					{
						text2 = SPRequestParameterUtility.GetValue<string>(Page.Request, "Identity");
					}
					if (string.IsNullOrEmpty(text2))
					{
						SPWeb web = SPContext.Current.Web;
						text2 = web.AllProperties["EntityInstanceID"] as string;
					}
					if (!string.IsNullOrEmpty(text2))
					{
						object[] identifierValuesFromIdentity = BdcUtility.GetIdentifierValuesFromIdentity(text2);
						if (identifierValuesFromIdentity != null && identifierValuesFromIdentity.Length > 0)
						{
							identifierValues = identifierValuesFromIdentity;
						}
					}
				}
			}
			return identifierValues;
		}
	}

	public IEntity SelectedConsumerEntity => entity;

	public BusinessDataItemBuilder()
	{
		Title = StringResourceManager.GetString(LocStringId.BusinessDataItemBuilder_Title);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetDesignTimeHtml()
	{
		if (!base.DesignMode && base.Zone == null)
		{
			return WCUtil.Text(LocStringId.BusinessDataWebPart_Preview_Not_Available);
		}
		EnsureChildControls();
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		RenderControl(htmlTextWriter);
		htmlTextWriter.Close();
		return stringWriter.ToString();
	}

	[LocalizableConnectionProvider("BusinessDataWebPart_SelectedItemConnection_Text", "BDWP Item", typeof(BusinessDataProviderConnectionPoint), AllowsMultipleConnections = true)]
	public IEntityInstanceProvider GetProvider()
	{
		return this;
	}

	public void SetConsumerSystemInstance(ILobSystemInstance lobSystemInstance)
	{
		this.lobSystemInstance = lobSystemInstance;
	}

	public void SetConsumerEntities(IList<IEntity> entities)
	{
		if (entities == null)
		{
			throw new ArgumentNullException("entities");
		}
		if (entities.Count > 1)
		{
			throw new ArgumentException("More than one entity passed to EntityInstanceBuilder.SetConsumerEntities");
		}
		using IEnumerator<IEntity> enumerator = entities.GetEnumerator();
		if (enumerator.MoveNext())
		{
			IEntity current = enumerator.Current;
			entity = current;
		}
	}

	public IEntityInstance GetEntityInstance(IView desiredView)
	{
		if (desiredView != null && !string.Equals(desiredView.Name, entity.GetDefaultSpecificFinderView().Name, StringComparison.Ordinal))
		{
			throw new NotSupportedException();
		}
		if (entityInstance == null)
		{
			entityInstance = BdcUtility.FindEntity(entity, entity.GetDefaultSpecificFinderView().Name, IdentifierValues, lobSystemInstance);
		}
		return entityInstance;
	}

	public string GetEntityInstanceId()
	{
		return Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.EncodeEntityInstanceId(IdentifierValues);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		string text = SPHttpUtility.HtmlEncode(GetEntityNameMessage());
		SetLiteralText("BDC_Profile_PageTitleLabel", text);
		SetLiteralText("BDC_Profile_SiteNameLabel", text);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		messagePanel = new MessagePanel();
		Controls.Add(messagePanel);
		if (base.DesignMode)
		{
			Hidden = false;
		}
		else
		{
			WebPartManager webPartManager = base.WebPartManager;
			if (webPartManager == null)
			{
				webPartManager = WebPartManager.GetCurrentWebPartManager(Page);
			}
			if (webPartManager != null && webPartManager.DisplayMode.AllowPageDesign)
			{
				Hidden = false;
			}
			else
			{
				Hidden = true;
			}
		}
		if (!Hidden)
		{
			if (HasTimeBombExpired)
			{
				messagePanel.AddMessage(MessageKind.Error, LocStringId.MultiPage_TrialExpired_Text);
			}
			else
			{
				messagePanel.AddMessage(MessageKind.Informative, LocStringId.BusinessDataItemBuilder_HelpText);
			}
		}
		base.CreateChildControls();
	}

	internal string GetEntityNameMessage()
	{
		string result;
		try
		{
			if (entity == null)
			{
				result = StringResourceManager.GetString(LocStringId.BusinessDataProfiles_TemplateTitle_Text);
			}
			else
			{
				try
				{
					INamedPropertyDictionary properties = entity.GetProperties();
					IEntityInstance entityInstance;
					if (properties.ContainsKey("Title") && (entityInstance = GetEntityInstance(null)) != null)
					{
						string text = properties["Title"] as string;
						if (text == null)
						{
							ULS.SendTraceTag(947482998u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Expected the CanonicalName property of entity '" + entity.Name + "' in LOB system '" + lobSystemInstance.Name + "' to be a string, but it was not.");
							text = properties["Title"].ToString();
						}
						result = Convert.ToString(entityInstance.GetFormatted(text), CultureInfo.InvariantCulture);
					}
					else if (entity.ContainsLocalizedDisplayName())
					{
						result = entity.GetLocalizedDisplayName();
					}
					else
					{
						result = entity.GetDefaultDisplayName();
						ILobSystem lobSystem = entity.GetLobSystem();
						ULS.SendTraceTag(947482999u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The CanonicalNamePropertyName property has not been defined for Application {0}, Entity {1}. Using the DefaultDisplayName as the title of the profile page.", lobSystem.GetDefaultDisplayName(), entity.GetDefaultDisplayName());
					}
				}
				catch (MetadataException e)
				{
					LogNameRetrievalError(entity, e);
					result = entity.Name;
				}
				catch (ArgumentException e2)
				{
					LogNameRetrievalError(entity, e2);
					result = entity.Name;
				}
				catch (AccessDeniedException e3)
				{
					LogError(e3, serious: true);
					result = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.BdcClients_BdcAccessDenied_Error), new object[2]
					{
						BdcUtility.GetLocalizedName(entity),
						BdcUtility.GetLocalizedName(GetSystemInstance(entity))
					});
				}
				catch (AuthenticationException ex)
				{
					LogError(ex, serious: true);
					result = BdcUtility.GetAccessDeniedErrorString(ex, displayCredentialsLink: false);
				}
			}
		}
		catch (Exception e4)
		{
			LogError(e4, serious: true);
			result = StringResourceManager.GetString(LocStringId.BdcClients_Unknown_Error);
		}
		return result;
	}

	private void SetLiteralText(string controlID, string text)
	{
		if (WCUtil.FindControl(Page.Controls, controlID) is Literal literal)
		{
			literal.Text = SPHttpUtility.NoEncode(text);
		}
	}

	private static ILobSystemInstance GetSystemInstance(IEntity entity)
	{
		ILobSystemInstance lobSystemInstance = null;
		using (IEnumerator<ILobSystemInstance> enumerator = entity.GetLobSystem().GetLobSystemInstances().Values.GetEnumerator())
		{
			if (enumerator.MoveNext())
			{
				ILobSystemInstance current = enumerator.Current;
				lobSystemInstance = current;
			}
		}
		if (lobSystemInstance == null)
		{
			throw new MetadataException("No system instance found for entity " + entity.Id.ToString(CultureInfo.InvariantCulture));
		}
		return lobSystemInstance;
	}

	private static void LogError(Exception e, bool serious)
	{
		if (serious)
		{
			ULS.SendExceptionTag(930115428u, ULSCat.msoulscat_SPS_BusinessData, e);
		}
		else
		{
			ULS.SendTraceTag(947483000u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "An exception occurred: " + e.ToString());
		}
	}

	private static void LogNameRetrievalError(IEntity entity, Exception e)
	{
		ILobSystem lobSystem = entity.GetLobSystem();
		ULS.SendTraceTag(947483001u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Error retrieving CanonicalNamePropertyName property for Application {0}, Entity {1}. Using the .Name property as the title of the profile page.", lobSystem.GetDefaultDisplayName(), entity.GetDefaultDisplayName());
		LogError(e, serious: false);
	}
}
