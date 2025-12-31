using System;
using System.Collections.Generic;
using System.Security;
using Microsoft.BusinessData.Infrastructure.SecureStore;

namespace Microsoft.Office.Server.Search.Connector.BDC;

public class SearchSSOProvider : ISecureStoreProvider
{
	private sealed class SecureStoreCredential : ISecureStoreCredential, IDisposable
	{
		private SecureString credential;

		private SecureStoreCredentialType credentialType;

		private bool disposed;

		public SecureString Credential => credential;

		public SecureStoreCredentialType CredentialType => credentialType;

		public void Dispose()
		{
			Dispose(disposing: true);
		}

		private void Dispose(bool disposing)
		{
			if (!disposed)
			{
				disposed = true;
				if (credential != null)
				{
					credential.Dispose();
				}
				if (disposing)
				{
					GC.SuppressFinalize(this);
				}
				disposed = true;
			}
		}

		public SecureStoreCredential(SecureString credential, SecureStoreCredentialType credentialType)
		{
			this.credential = credential;
			this.credentialType = credentialType;
		}

		~SecureStoreCredential()
		{
			Dispose(disposing: false);
		}
	}

	internal const string APPID = "CrawlRule";

	[ThreadStatic]
	private static SecureString threadLocalUserName;

	[ThreadStatic]
	private static SecureString threadLocalPassword;

	public ISecureStoreProviderInformation ProviderInformation
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	internal static void SetCredentials(string userName, string passWord)
	{
		threadLocalUserName = null;
		threadLocalUserName = null;
		if (!string.IsNullOrEmpty(userName))
		{
			threadLocalUserName = new SecureString();
			foreach (char c in userName)
			{
				threadLocalUserName.AppendChar(c);
			}
		}
		if (!string.IsNullOrEmpty(passWord))
		{
			threadLocalPassword = new SecureString();
			foreach (char c2 in passWord)
			{
				threadLocalPassword.AppendChar(c2);
			}
		}
	}

	public SecureStoreCredentialCollection GetCredentials(string appId)
	{
		IList<ISecureStoreCredential> list = new List<ISecureStoreCredential>(2);
		list.Add(new SecureStoreCredential(threadLocalUserName, SecureStoreCredentialType.UserName));
		list.Add(new SecureStoreCredential(threadLocalPassword, SecureStoreCredentialType.Password));
		return new SecureStoreCredentialCollection(list);
	}

	public SecureStoreCredentialCollection GetCredentialsUsingTicket(string ticket, string appId)
	{
		throw new NotImplementedException();
	}

	public SecureStoreCredentialCollection GetRestrictedCredentials(string appId)
	{
		return GetCredentials(appId);
	}

	public string IssueTicket()
	{
		throw new NotImplementedException();
	}

	public void DeleteCredentials(string appId)
	{
		throw new NotImplementedException();
	}
}
