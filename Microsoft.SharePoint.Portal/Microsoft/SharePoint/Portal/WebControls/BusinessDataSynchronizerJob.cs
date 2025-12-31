using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[Obsolete("This method is obsolete.")]
internal class BusinessDataSynchronizerJob : LongRunningOperationJob
{
	internal string SrpName;

	internal SPWeb Web;

	internal Guid WebId = Guid.Empty;

	internal Guid ListId = Guid.Empty;

	internal string ColumnName;

	internal string ColumnTitle;

	private int failureCount;

	private int successCount;

	public override void DoWork()
	{
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		string text = null;
		LobSystemInstance lobSystemInstance = null;
		Entity entity = null;
		checked
		{
			try
			{
				sPSite = new SPSite(base.SiteId);
				sPWeb = sPSite.OpenWeb(WebId);
				SPList list = sPWeb.Lists.GetList(ListId, fetchMetadata: true);
				base.JobTitle = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.BusinessDataSync_Title), new object[1] { ColumnTitle }));
				base.TotalOperationsToBePerformed = list.ItemCount - list.Folders.Count;
				base.OperationsPerformed = 0;
				base.StatusDescription = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.BusinessDataSync_UpdateProgress_Text), new object[2]
				{
					base.OperationsPerformed + 1,
					base.TotalOperationsToBePerformed
				});
				UpdateStatus();
				SqlSessionProvider.Instance().SetSharedResourceProviderToUse(SrpName);
				SPField fieldByInternalName = list.Fields.GetFieldByInternalName(ColumnName);
				if (!(fieldByInternalName is BusinessDataField))
				{
					throw new BusinessDataListConfigurationException("The field " + ColumnName + " is not a business data field");
				}
				BusinessDataField businessDataField = (BusinessDataField)fieldByInternalName;
				base.OperationsPerformed = 0;
				businessDataField.GetSecondaryFieldsNames();
				string property = businessDataField.GetProperty("SecondaryFieldWssNames");
				if (!string.IsNullOrEmpty(property))
				{
					property.Split(':');
				}
				lobSystemInstance = ApplicationRegistry.GetLobSystemInstanceByName(businessDataField.SystemInstanceName);
				entity = lobSystemInstance.GetEntities()[businessDataField.EntityName];
				entity.GetSpecificFinderView();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(925989425u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception thrown while synchronizing business data " + ex.ToString());
				text = BdcClientUtil.ConstructErrorMessage(ex, lobSystemInstance, entity, execution: true, javaScriptSsoUrl: false);
			}
			finally
			{
				StringBuilder stringBuilder = new StringBuilder();
				if (text == null)
				{
					stringBuilder.Append(StringResourceManager.GetString(LocStringId.BusinessDataSync_UpdateSuccess_Text));
				}
				stringBuilder.Append("<br>");
				stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.BusinessDataSync_ItemsUpdated_Text), new object[1] { successCount }));
				if (failureCount > 0)
				{
					stringBuilder.Append("<br>");
					stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.BusinessDataSync_ItemsFailed_Error), new object[2]
					{
						failureCount,
						SPEncode.HtmlEncode(lobSystemInstance.Name)
					}));
				}
				if (text != null)
				{
					stringBuilder.Append("<br>");
					stringBuilder.Append(text);
				}
				base.StatusDescription = stringBuilder.ToString();
				sPSite?.Close();
				sPWeb?.Close();
				Dispose();
			}
		}
	}

	private void UpdateListItem(SPListItem item, BusinessDataField bizDataField, LobSystemInstance sysinst, Entity entity, Microsoft.Office.Server.ApplicationRegistry.MetadataModel.View view, string[] secondaryBdcFieldNames, string[] secondaryWssFieldNames)
	{
		string bdcFieldName = bizDataField.BdcFieldName;
		string text = null;
		checked
		{
			try
			{
				text = (string)item[bizDataField.RelatedField];
				if (text == null)
				{
					base.OperationsPerformed++;
					return;
				}
				object[] subIdentifierValues = EntityInstanceIdEncoder.DecodeEntityInstanceId(text);
				IEntityInstance entityInstance = entity.FindSpecific(subIdentifierValues, sysinst);
				IList<object> identifierValues = entityInstance.GetIdentifierValues();
				object[] array = new object[identifierValues.Count];
				for (int i = 0; i < array.Length; i++)
				{
					array[i] = identifierValues[i];
				}
				item[bizDataField.RelatedField] = EntityInstanceIdEncoder.EncodeEntityInstanceId(array);
				foreach (Field field in view.Fields)
				{
					string name = field.Name;
					if (name == bdcFieldName)
					{
						item[bizDataField.InternalName] = Convert.ToString(entityInstance.GetFormatted(field), CultureInfo.InvariantCulture);
					}
					for (int j = 0; j < secondaryBdcFieldNames.Length; j++)
					{
						if (name == secondaryBdcFieldNames[j])
						{
							item[secondaryWssFieldNames[j]] = Convert.ToString(entityInstance.GetFormatted(field), CultureInfo.InvariantCulture);
						}
					}
				}
			}
			catch (ObjectNotFoundException ex)
			{
				ULS.SendTraceTag(925989426u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Object not found while synchronizing business data item with ID {0}, exception {1}", new object[2]
				{
					text,
					ex.ToString()
				}));
				failureCount++;
			}
			item.Update();
			successCount++;
			base.OperationsPerformed++;
		}
	}
}
