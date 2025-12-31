using System.IO;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(Name = "Attachment", ServerTypeId = "abd102de-1731-4be2-ae7e-3515371cc5c7", ReadStreamMethodClientName = "OpenBinaryStream", WriteStreamMethodClientName = "SaveBinaryStream", DeleteMethodClientName = "DeleteObject", ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", ObjectIdentityPropertyName = "Microsoft.SharePoint.SPObjectFactory.GetCanonicalId", FactoryType = typeof(SPObjectFactory), EntityKeyPropertyNames = "FileName", SampleUrl = "{apiroot}/web/lists({listid})/items({itemid})/attachmentfiles({filename})")]
internal sealed class SPAttachment_Client
{
	private SPListItem m_item;

	private string m_serverRelativeUrl;

	[ClientCallable]
	public string ServerRelativeUrl => m_serverRelativeUrl;

	[ClientCallable]
	public string FileName
	{
		get
		{
			int num = m_serverRelativeUrl.LastIndexOf('/');
			if (num > 0)
			{
				return m_serverRelativeUrl.Substring(num + 1);
			}
			return m_serverRelativeUrl;
		}
	}

	internal SPListItem Item => m_item;

	internal SPAttachment_Client(SPListItem item, string serverRelativeUrl)
	{
		m_item = item;
		m_serverRelativeUrl = serverRelativeUrl;
	}

	[ClientCallableMethod(OperationType = OperationType.Read, ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal Stream OpenBinaryStream()
	{
		SPFile fileByServerRelativeUrl_Client = m_item.ParentList.Lists.Web.GetFileByServerRelativeUrl_Client(m_serverRelativeUrl);
		return fileByServerRelativeUrl_Client.OpenBinaryStream();
	}

	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.IntrinsicRESTful)]
	internal void SaveBinaryStream(Stream stream)
	{
		SPFile fileByServerRelativeUrl_Client = m_item.ParentList.Lists.Web.GetFileByServerRelativeUrl_Client(m_serverRelativeUrl);
		fileByServerRelativeUrl_Client.SaveBinary(stream);
	}

	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	internal void Delete()
	{
		m_item.Attachments.DeleteNow(FileName);
	}
}
