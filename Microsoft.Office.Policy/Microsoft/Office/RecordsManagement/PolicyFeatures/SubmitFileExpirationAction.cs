using System;
using System.IO;
using System.Xml;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

internal class SubmitFileExpirationAction : BaseExpirationAction
{
	private SPOfficialFileHost m_targetHost;

	private static string[] OfficialFileActionAsString = new string[3] { "Copy", "Move", "Link" };

	public SubmitFileExpirationAction(SPOfficialFileHost targetHost)
	{
		m_targetHost = targetHost;
	}

	protected override ExpirationPostActions RunExpirationWithPostActions(SPListItem item, XmlNode parametersData, DateTime expireDate)
	{
		if (m_targetHost == null)
		{
			ULS.SendTraceTag(2020569703u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Target Host with was not found. The record and document center connections may have changed");
			return ExpirationPostActions.None;
		}
		string url = item.Web.Url;
		string serverRelativeUrl = item.Web.ServerRelativeUrl;
		string text = m_targetHost.OfficialFileUrl.AbsoluteUri.Substring(0, m_targetHost.OfficialFileUrl.AbsoluteUri.Length - "/_vti_bin/officialfile.asmx".Length);
		if (string.Compare(text, url, StringComparison.OrdinalIgnoreCase) == 0)
		{
			ULS.SendTraceTag(1664444015u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Retention: Attempt to send file {0} within the same site {1}. Action skipped", item.Url, text);
			Utility.WriteItemCustomAuditEvent(item.ParentList, SPUrlUtility.CombineUrl(serverRelativeUrl, item.Url), PolicyResourceManager.Ids.AuditEvent_ProcessingExpiredItem, PolicyResourceManager.Ids.AuditSource_ExpirationPolicy, "<Expiration Action><Action>Transfer process was skipped because the item was already present at the target</Action><TransferMode>" + OfficialFileActionAsString[(int)m_targetHost.Action] + "</TransferMode><Target>" + SPHttpUtility.HtmlEncode(m_targetHost.OfficialFileName) + "</Target></Expiration Action>");
			ExpirationPostActions expirationPostActions = ExpirationPostActions.RecalcExpirationDate;
			if (Records.IsRecord(item))
			{
				expirationPostActions |= ExpirationPostActions.UndoCheckOutBeforeUpdate | ExpirationPostActions.KeepCheckedOutToSystem;
			}
			return expirationPostActions;
		}
		ExpirationPostActions expirationPostActions2 = ExpirationPostActions.None;
		string additionalInfo = string.Empty;
		bool isLink = false;
		Exception ex = null;
		string text2 = item.Url;
		bool flag = false;
		if (item.FileSystemObjectType == SPFileSystemObjectType.File)
		{
			SPFile file = item.File;
			if (file == null)
			{
				ULS.SendTraceTag(2020569702u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Item did not have an associated file object: {0}", item.Url);
				return expirationPostActions2;
			}
			string url2 = file.Url;
			text2 = url2;
			if (AllowSubmission(file, out isLink))
			{
				try
				{
					Utility.WriteItemCustomAuditEvent(item.ParentList, SPUrlUtility.CombineUrl(serverRelativeUrl, item.Url), PolicyResourceManager.Ids.AuditEvent_ProcessingExpiredItem, PolicyResourceManager.Ids.AuditSource_ExpirationPolicy, "<Expiration Action><Action>Initiated transfer process</Action><TransferMode>" + OfficialFileActionAsString[(int)m_targetHost.Action] + "</TransferMode><Target>" + SPHttpUtility.HtmlEncode(m_targetHost.OfficialFileName) + "</Target></Expiration Action>");
					Microsoft.Office.DocumentManagement.CommonUtility.EnsureSiteUsers(item);
					OfficialFileResult officialFileResult = EcmDocumentRouter.SubmitFile15(file, m_targetHost, SPOfficialFileSubmissionMode.ExpirationPolicy, string.Empty, out additionalInfo);
					flag = officialFileResult == OfficialFileResult.Success || officialFileResult == OfficialFileResult.MoreInformation;
				}
				catch (Exception ex2)
				{
					flag = false;
					ex = ex2;
				}
			}
			else
			{
				if (isLink)
				{
					ULS.SendTraceTag(963145060u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "The item {0} has already been sent to another site and replaced by a link to its new location.  The transfer to a new location policy action cannot be performed on links.", url2);
				}
				else
				{
					ULS.SendTraceTag(963145061u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Item {0} was not transferred. The transfer to a new location policy action cannot be performed on aspx and webpart documents.", url2);
				}
				expirationPostActions2 = ExpirationPostActions.RecalcExpirationDate;
				flag = true;
			}
		}
		else if (item.ContentTypeId.IsChildOf(DlcContentTypeIds.DocumentSet))
		{
			DocumentSet documentSet = DocumentSet.GetDocumentSet(item.Folder, item);
			if (documentSet == null)
			{
				ULS.SendTraceTag(943092343u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Item is not a document set object: {0}", item.Url);
				return ExpirationPostActions.None;
			}
			string url3 = documentSet.Folder.Url;
			text2 = url3;
			try
			{
				Utility.WriteItemCustomAuditEvent(item.ParentList, documentSet.Folder.ServerRelativeUrl, PolicyResourceManager.Ids.AuditEvent_ProcessingExpiredItem, PolicyResourceManager.Ids.AuditSource_ExpirationPolicy, "<Expiration Action><Action>Initiated transfer process for document set</Action><TransferMode>" + OfficialFileActionAsString[(int)m_targetHost.Action] + "</TransferMode><Target>" + SPHttpUtility.HtmlEncode(m_targetHost.OfficialFileName) + "</Target></Expiration Action>");
				OfficialFileResult officialFileResult2 = EcmDocumentRouter.SubmitDocset15(documentSet, m_targetHost, SPOfficialFileSubmissionMode.ExpirationPolicy, string.Empty, out additionalInfo);
				flag = officialFileResult2 == OfficialFileResult.Success || officialFileResult2 == OfficialFileResult.MoreInformation;
			}
			catch (Exception ex3)
			{
				flag = false;
				ex = ex3;
			}
		}
		if (!flag)
		{
			ULS.SendTraceTag(2020569704u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Failed to submit file {0}:\n\n{1}", text2, (ex != null) ? ex.ToString() : additionalInfo);
		}
		else if (expirationPostActions2 == ExpirationPostActions.None)
		{
			expirationPostActions2 = ((m_targetHost.Action != SPOfficialFileAction.Move) ? ((ExpirationPostActions)(0x11 | ((m_targetHost.Action != SPOfficialFileAction.Copy) ? 4 : 0))) : ExpirationPostActions.None);
		}
		if (Records.IsRecord(item))
		{
			expirationPostActions2 |= ExpirationPostActions.UndoCheckOutBeforeUpdate | ExpirationPostActions.KeepCheckedOutToSystem;
		}
		return expirationPostActions2;
	}

	private static bool AllowSubmission(SPFile file, out bool isLink)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		string extension = Path.GetExtension(file.Url);
		isLink = file.Item.Properties.ContainsKey(Microsoft.Office.DocumentManagement.CommonUtility.StubPropertyKey);
		if (file.ProgID != "SharePoint.WebPartPage.Document" && !extension.EndsWith("aspx", StringComparison.OrdinalIgnoreCase))
		{
			return !isLink;
		}
		return false;
	}
}
