using System;
using System.Security;
using System.ServiceModel;
using System.ServiceModel.Channels;
using System.ServiceModel.Dispatcher;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.BusinessData.SystemSpecific;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.Wcf;

internal class SuppliedSoapHeaderMessageInspector : IClientMessageInspector
{
	private Type soapHeaderType;

	private SecureString secureUsername;

	private SecureString securePassword;

	public SuppliedSoapHeaderMessageInspector(ISecureStoreProvider ssoProvider, string secondarySsoApplicationId, Type soapHeaderType)
	{
		if (ssoProvider == null)
		{
			throw new ArgumentNullException("ssoProvider");
		}
		if (string.IsNullOrEmpty(secondarySsoApplicationId))
		{
			throw new ArgumentNullException("secondarySsoApplicationId");
		}
		if (soapHeaderType == null)
		{
			throw new ArgumentNullException("soapHeaderType");
		}
		if (!soapHeaderType.IsSubclassOf(typeof(MessageHeader)))
		{
			throw new ArgumentException("soapHeaderType");
		}
		this.soapHeaderType = soapHeaderType;
		using (new SPMonitoredScope("SuppliedSoapHeaderMessageInspector.Ctor: ssoProvider.GetRestrictedCredentials: ssoProviderType : " + ssoProvider.GetType()))
		{
			using SecureStoreCredentialCollection secureStoreCredentialCollection = ssoProvider.GetRestrictedCredentials(secondarySsoApplicationId);
			if (secureStoreCredentialCollection == null)
			{
				return;
			}
			foreach (ISecureStoreCredential item in secureStoreCredentialCollection)
			{
				switch (item.CredentialType)
				{
				case SecureStoreCredentialType.UserName:
				case SecureStoreCredentialType.WindowsUserName:
					secureUsername = item.Credential.Copy();
					break;
				case SecureStoreCredentialType.Password:
				case SecureStoreCredentialType.WindowsPassword:
					securePassword = item.Credential.Copy();
					break;
				}
				if (securePassword != null && secureUsername != null)
				{
					break;
				}
			}
			if (secureUsername == null || securePassword == null)
			{
				throw new FormatException(Resources.ResourceManager.GetString("ApplicationRegistry_WcfConnectionManager_SsoUsernameOrPwdNull"));
			}
		}
	}

	public void AfterReceiveReply(ref Message reply, object correlationState)
	{
	}

	public object BeforeSendRequest(ref Message request, IClientChannel channel)
	{
		object obj = Activator.CreateInstance(soapHeaderType);
		MessageHeader header = (MessageHeader)obj;
		if (obj is IUsernamePassword usernamePassword)
		{
			usernamePassword.UserName = secureUsername;
			usernamePassword.Password = securePassword;
		}
		request.Headers.Add(header);
		return null;
	}
}
