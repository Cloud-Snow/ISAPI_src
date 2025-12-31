using System;
using System.Configuration;
using System.IO;
using System.Reflection;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint;

internal static class SendInvitationMailProvider
{
	internal class InvitationMailSenderProxy : ISendInvitationMail
	{
		private const string SendAnonymousItemSharingMailMethodName = "SendAnonymousItemSharingMail";

		private const string SendAuthenticatedItemSharingMailMethodName = "SendAuthenticatedItemSharingMail";

		private const string SendSiteSharingMailMethodName = "SendSiteSharingMail";

		private static Type[] SendAnonymousItemSharingMailParameterTypes = new Type[6]
		{
			typeof(string),
			typeof(string),
			typeof(string),
			typeof(string),
			typeof(string),
			typeof(string)
		};

		private static Type[] SendAuthenticatedItemSharingMailParameterTypes = new Type[5]
		{
			typeof(string),
			typeof(string),
			typeof(string),
			typeof(string),
			typeof(string)
		};

		private static Type[] SendSiteSharingMailParameterTypes = new Type[5]
		{
			typeof(string),
			typeof(string),
			typeof(string),
			typeof(string),
			typeof(string)
		};

		private readonly object mailSender;

		private readonly MethodInfo sendAnonymousItemSharingMailMethod;

		private readonly MethodInfo sendAuthenticatedItemSharingMailMethod;

		private readonly MethodInfo sendSiteSharingMailMethod;

		public InvitationMailSenderProxy(object mailSender)
		{
			this.mailSender = mailSender;
			Type type = mailSender.GetType();
			sendAnonymousItemSharingMailMethod = type.GetMethod("SendAnonymousItemSharingMail", SendAnonymousItemSharingMailParameterTypes);
			sendAuthenticatedItemSharingMailMethod = type.GetMethod("SendAuthenticatedItemSharingMail", SendAuthenticatedItemSharingMailParameterTypes);
			sendSiteSharingMailMethod = type.GetMethod("SendSiteSharingMail", SendSiteSharingMailParameterTypes);
		}

		public bool SendAnonymousItemSharingMail(string inviterName, string inviteeEmail, string message, string itemName, string anonymousItemLink, string authenticatedItemLink)
		{
			bool result = false;
			if (sendAnonymousItemSharingMailMethod != null)
			{
				result = (bool)sendAnonymousItemSharingMailMethod.Invoke(mailSender, new object[6] { inviterName, inviteeEmail, message, itemName, anonymousItemLink, authenticatedItemLink });
			}
			else
			{
				ULS.SendTraceTag(2430938u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Mail provider does not implement SendAnonymousItemSharingMail method");
			}
			return result;
		}

		public bool SendAuthenticatedItemSharingMail(string inviterName, string inviteeEmail, string message, string itemName, string authenticatedItemLink)
		{
			bool result = false;
			if (sendAuthenticatedItemSharingMailMethod != null)
			{
				result = (bool)sendAuthenticatedItemSharingMailMethod.Invoke(mailSender, new object[5] { inviterName, inviteeEmail, message, itemName, authenticatedItemLink });
			}
			else
			{
				ULS.SendTraceTag(2430939u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Mail provider does not implement SendAuthenticatedItemSharingMail method");
			}
			return result;
		}

		public bool SendSiteSharingMail(string inviterName, string inviteeEmail, string message, string siteName, string authenticatedSiteLink)
		{
			bool result = false;
			if (sendSiteSharingMailMethod != null)
			{
				result = (bool)sendSiteSharingMailMethod.Invoke(mailSender, new object[5] { inviterName, inviteeEmail, message, siteName, authenticatedSiteLink });
			}
			else
			{
				ULS.SendTraceTag(2430940u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Mail provider does not implement SendSiteSharingMail method");
			}
			return result;
		}
	}

	private const string QuickShareSharingProviderKey = "QuickShare_SharingProvider";

	private static ISendInvitationMail invitationMailSender;

	private static bool invitationMailSenderLoaded;

	internal static ISendInvitationMail InvitationMailSender
	{
		get
		{
			if (!invitationMailSenderLoaded)
			{
				Load();
				invitationMailSenderLoaded = true;
			}
			return invitationMailSender;
		}
	}

	private static string GetConfigData(string key)
	{
		string text = ConfigurationManager.AppSettings[key];
		if (text != null)
		{
			text = text.Trim();
			ULS.SendTraceTag(2430930u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SendInvitationMailProvider.GetConfigData found value '{0}' for key '{1}'", text, key);
		}
		return text;
	}

	private static void Load()
	{
		string configData = GetConfigData("QuickShare_SharingProvider");
		if (string.IsNullOrEmpty(configData))
		{
			ULS.SendTraceTag(2430931u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SendInvitationMailProvider.GetConfigData returned an empty value for the mail provider key");
			return;
		}
		string[] array = configData.Split(new char[1] { ',' }, 2);
		if (array.Length != 2)
		{
			ULS.SendTraceTag(2430932u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SendInvitationMailProvider.GetConfigData returned an invalid value for the mail provider key");
		}
		else
		{
			invitationMailSender = LoadProvider(array[1], array[0]);
		}
	}

	private static ISendInvitationMail LoadProvider(string assemblyNameFQ, string classNameFQ)
	{
		ISendInvitationMail result = null;
		if (!string.IsNullOrEmpty(assemblyNameFQ) && !string.IsNullOrEmpty(classNameFQ))
		{
			ULS.SendTraceTag(2430933u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SendInvitationMailProvider.LoadProvider is creating an instance of mail provider '{0}' in assembly '{1}'", classNameFQ, assemblyNameFQ);
			try
			{
				Assembly assembly = Assembly.Load(assemblyNameFQ);
				if (assembly != null)
				{
					object obj = assembly.CreateInstance(classNameFQ);
					if (obj != null)
					{
						result = new InvitationMailSenderProxy(obj);
						ULS.SendTraceTag(2430934u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SendInvitationMailProvider.LoadProvider created an instance of the mail provider");
					}
					else
					{
						ULS.SendTraceTag(2430935u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SendInvitationMailProvider.LoadProvider could not create an instance of the mail provider");
					}
				}
				else
				{
					ULS.SendTraceTag(2430936u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SendInvitationMailProvider.LoadProvider could not load the mail provider's assembly");
				}
			}
			catch (IOException ex)
			{
				ULS.SendTraceTag(1370053u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SendInvitationMailProvider:LoadProvider failed exception:" + ex.Message);
			}
			catch (BadImageFormatException ex2)
			{
				ULS.SendTraceTag(1370054u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SendInvitationMailProvider:LoadProvider failed exception:" + ex2.Message);
			}
			catch (MissingMethodException ex3)
			{
				ULS.SendTraceTag(1370055u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SendInvitationMailProvider:LoadProvider failed exception:" + ex3.Message);
			}
			catch (TargetInvocationException ex4)
			{
				ULS.SendTraceTag(2414681u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SendInvitationMailProvider:LoadProvider failed exception:" + ex4.Message);
			}
		}
		else
		{
			ULS.SendTraceTag(2430937u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SendInvitationMailProvider.LoadProvider received empty assembly or class name");
		}
		return result;
	}
}
