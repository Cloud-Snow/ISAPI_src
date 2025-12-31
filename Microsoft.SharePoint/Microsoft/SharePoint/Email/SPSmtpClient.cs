using System;
using System.Diagnostics;
using System.Globalization;
using System.Net.Mail;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Email;

internal class SPSmtpClient : IDisposable
{
	private static class Utilities
	{
		internal static X509Certificate2 FindCertificateByThumbprint(StoreName storeName, string certificateThumbprint)
		{
			if (string.IsNullOrEmpty(certificateThumbprint))
			{
				throw new ArgumentNullException("certificateThumbprint");
			}
			X509Store x509Store = null;
			X509Certificate2 result = null;
			try
			{
				x509Store = new X509Store(storeName, StoreLocation.LocalMachine);
				x509Store.Open(OpenFlags.ReadOnly);
				X509Certificate2Collection x509Certificate2Collection = x509Store.Certificates.Find(X509FindType.FindByThumbprint, certificateThumbprint, validOnly: false);
				if (x509Certificate2Collection != null && x509Certificate2Collection.Count == 1)
				{
					result = new X509Certificate2(x509Certificate2Collection[0]);
				}
			}
			catch (CryptographicException)
			{
			}
			finally
			{
				x509Store?.Close();
			}
			return result;
		}

		internal static bool GetPropertyValueFromWebApplicationPropertyBag<T>(SPWebApplication webApplication, string key, out T propertyValue)
		{
			bool result = false;
			propertyValue = default(T);
			if (webApplication.Properties != null && webApplication.Properties.ContainsKey(key) && webApplication.Properties[key] is T)
			{
				propertyValue = (T)webApplication.Properties[key];
				result = true;
			}
			return result;
		}
	}

	private ULSCat m_ULSCat = ULSCat.msoulscat_WSS_Email;

	private SPWebApplication m_webApp;

	private SmtpClient m_client;

	private bool m_overrideEnvelopeSender;

	private SmtpClient m_clientAlt;

	private bool m_overrideEnvelopeSenderAlt;

	private SPSite m_site;

	private MailAddress m_sender;

	private MailAddress m_senderWebApp;

	private MailAddress m_replyTo;

	public bool CanSend
	{
		get
		{
			if (!string.IsNullOrEmpty(m_client.Host))
			{
				return m_sender != null;
			}
			return false;
		}
	}

	public int Timeout
	{
		get
		{
			return m_client.Timeout;
		}
		set
		{
			m_client.Timeout = value;
		}
	}

	internal SPSite Site => m_site;

	public SPSmtpClient(SPWebApplication webApp)
	{
		m_webApp = webApp;
		m_client = new SmtpClient();
		if (SPMailMessageHelper.IsEAIEnabled())
		{
			m_client.DeliveryFormat = SmtpDeliveryFormat.International;
		}
		if (webApp.OutboundMailServiceInstance != null)
		{
			m_client.Host = webApp.OutboundMailServiceInstance.Server.Name;
		}
		else
		{
			ULS.SendTraceTag(2101276u, m_ULSCat, ULSTraceLevel.Monitorable, "Outbound smtp server is not set.");
		}
		m_client.UseDefaultCredentials = true;
		if (SPMailMessageHelper.IsOutboundMailPortAndEnableSslEnabled())
		{
			if (m_webApp.OutboundMailPort > 0 && m_webApp.OutboundMailPort <= 65535)
			{
				m_client.Port = m_webApp.OutboundMailPort;
			}
			if (m_webApp.OutboundMailEnableSsl.HasValue)
			{
				m_client.EnableSsl = m_webApp.OutboundMailEnableSsl.Value;
			}
		}
		if (SPMailMessageHelper.IsOutboundMailClientCertificateEnabled())
		{
			string outboundMailCertificateThumbprint = webApp.OutboundMailCertificateThumbprint;
			ConfigureClientCertificate(m_client, outboundMailCertificateThumbprint, m_ULSCat);
		}
		bool flag = SPMailMessageHelper.IsOutboundMailAllowOverrideEnvelopeSenderEnabled();
		if (flag)
		{
			m_overrideEnvelopeSender = m_webApp.OutboundMailOverrideEnvelopeSender.HasValue && m_webApp.OutboundMailOverrideEnvelopeSender.Value;
		}
		if (SPMailMessageHelper.IsTryAlternateSmtpServerEnabled())
		{
			m_clientAlt = CreateAlternateSmtpClient(webApp, m_ULSCat);
			if (flag && Utilities.GetPropertyValueFromWebApplicationPropertyBag<bool>(webApp, "AltOutboundMailOverrideEnvelopeSender", out var propertyValue))
			{
				m_overrideEnvelopeSenderAlt = propertyValue;
			}
		}
		if (flag && !string.IsNullOrEmpty(m_webApp.OutboundMailSenderAddress))
		{
			m_senderWebApp = new MailAddress(m_webApp.OutboundMailSenderAddress);
		}
		if (m_site != null)
		{
			if (!string.IsNullOrEmpty(m_site.OutgoingEmailAddress))
			{
				m_sender = new MailAddress(m_site.OutgoingEmailAddress);
			}
		}
		else if (flag)
		{
			m_sender = m_senderWebApp;
		}
		else if (!string.IsNullOrEmpty(m_webApp.OutboundMailSenderAddress))
		{
			m_sender = new MailAddress(m_webApp.OutboundMailSenderAddress);
		}
		if (!string.IsNullOrEmpty(m_webApp.OutboundMailReplyToAddress))
		{
			m_replyTo = new MailAddress(m_webApp.OutboundMailReplyToAddress);
		}
		if (m_sender == null)
		{
			ULS.SendTraceTag(2101277u, m_ULSCat, ULSTraceLevel.Monitorable, "Outbound smtp server is not set.");
		}
	}

	public SPSmtpClient(SPSite site)
		: this(site.WebApplication)
	{
		m_site = site;
	}

	public void Dispose()
	{
		Dispose(disposing: true);
	}

	public void Dispose(bool disposing)
	{
		if (!disposing)
		{
			return;
		}
		try
		{
			m_client.Dispose();
		}
		catch (InvalidOperationException)
		{
		}
		try
		{
			if (m_clientAlt != null)
			{
				m_clientAlt.Dispose();
			}
		}
		catch (InvalidOperationException)
		{
		}
	}

	public bool TrySend(System.Net.Mail.MailMessage msg)
	{
		ULS.SendTraceTag(6140764u, m_ULSCat, ULSTraceLevel.Monitorable, "SPSMTPClient.TrySend::start");
		bool result = false;
		try
		{
			Send(msg);
			result = true;
			ULS.SendTraceTag(6140765u, m_ULSCat, ULSTraceLevel.Monitorable, "SPSMTPClient.TrySend::success");
		}
		catch (Exception ex)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "SPSMTPClient.TrySend::Exception caught; return value from TrySend will be false.  Exception: {0}", new object[1] { ex.ToString() });
			ULS.SendTraceTag(6140766u, m_ULSCat, ULSTraceLevel.Monitorable, output);
		}
		return result;
	}

	internal void Send(System.Net.Mail.MailMessage msg)
	{
		ULS.SendTraceTag(5857310u, m_ULSCat, ULSTraceLevel.Monitorable, "SPSMTPClient.Send::start");
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSmtpClient", TaggingUtilities.ReserveTag(5587154u), TaggingUtilities.ReserveTag(5587155u), TaggingUtilities.ReserveTag(5587156u), PCID.SendEmailStart, PCID.SendEmailSuccess);
		string text = null;
		if (msg == null)
		{
			text = string.Format(CultureInfo.InvariantCulture, "Failed sending mail. Email message is null.");
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6140767u), text);
			ULS.SendTraceTag(6140768u, m_ULSCat, ULSTraceLevel.Monitorable, text);
			throw new ArgumentNullException("msg", text);
		}
		if ((msg.To == null || msg.To.Count <= 0) && (msg.Bcc == null || msg.Bcc.Count <= 0) && (msg.CC == null || msg.CC.Count <= 0))
		{
			text = string.Format(CultureInfo.InvariantCulture, "Failed sending mail. Mail Subject: {0}. Error: No Recipients provided.", new object[1] { msg.Subject });
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5857311u), text);
			ULS.SendTraceTag(5857312u, m_ULSCat, ULSTraceLevel.Monitorable, text);
			throw new InvalidOperationException(text);
		}
		if (!CanSend)
		{
			text = string.Format(CultureInfo.InvariantCulture, "Failed sending mail to recipients: {0}. Mail Subject: {1}. Error: Outbound smtp server is not set.", new object[2]
			{
				msg.To.ToString(),
				msg.Subject
			});
			ULS.SendTraceTag(2101278u, m_ULSCat, ULSTraceLevel.Monitorable, text);
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5587157u), text);
			throw new InvalidOperationException(text);
		}
		bool flag = false;
		int num = 3;
		for (int i = 1; i <= num; i++)
		{
			if (flag)
			{
				break;
			}
			bool flag2 = i == 1 && CanUseAlternateSmtpClient(msg);
			try
			{
				string text2 = string.Empty;
				if (ULS.ShouldTrace(m_ULSCat, ULSTraceLevel.Verbose))
				{
					text2 = " Stack Trace: " + new StackTrace().ToString();
				}
				ULS.SendTraceTag(2434965u, m_ULSCat, ULSTraceLevel.Medium, "Beginning attempt {2} to send mail to recipients: {0}. Mail Subject: {1}.{3}", msg.To.ToString(), msg.Subject, i, text2);
				SendOnce(msg, flag2);
				ULS.SendTraceTag(2434966u, m_ULSCat, ULSTraceLevel.Medium, "Succeeded on attempt {2} to send mail to recipients: {0}. Mail Subject: {1}.{3}", msg.To.ToString(), msg.Subject, i, text2);
				flag = true;
			}
			catch (ArgumentNullException ex)
			{
				text = string.Format(CultureInfo.InvariantCulture, "Failed attempt {3} sending mail to recipients: {0}. Mail Subject: {1}. Error: ArgumentNullException while sending email: {2}", msg.To.ToString(), msg.Subject, ex.ToString(), i);
				ULS.SendTraceTag(2101279u, m_ULSCat, ULSTraceLevel.Monitorable, text);
				if (!flag2)
				{
					sPReliabilityMonitor.UnexpectedFailure(text);
					throw;
				}
			}
			catch (ObjectDisposedException ex2)
			{
				text = string.Format(CultureInfo.InvariantCulture, "Failed attempt {3} sending mail to recipients: {0}. Mail Subject: {1}. Error: ObjectDisposedException while sending email: {2}", msg.To.ToString(), msg.Subject, ex2.ToString(), i);
				ULS.SendTraceTag(2101280u, m_ULSCat, ULSTraceLevel.Monitorable, text);
				if (!flag2)
				{
					sPReliabilityMonitor.UnexpectedFailure(text);
					throw;
				}
			}
			catch (InvalidOperationException ex3)
			{
				text = string.Format(CultureInfo.InvariantCulture, "Failed attempt {3} sending mail to recipients: {0}. Mail Subject: {1}. Error: InvalidOperationException while sending email: {2}", msg.To.ToString(), msg.Subject, ex3.ToString(), i);
				ULS.SendTraceTag(2101281u, m_ULSCat, ULSTraceLevel.Monitorable, text);
				if (!flag2)
				{
					sPReliabilityMonitor.UnexpectedFailure(text);
					throw;
				}
			}
			catch (SmtpFailedRecipientsException ex4)
			{
				text = string.Format(CultureInfo.InvariantCulture, "Failed attempt {3} sending mail to recipients: {0}. Mail Subject: {1}. Error: SmtpFailedRecipientsException while sending email: {2}", msg.To.ToString(), msg.Subject, ex4.ToString(), i);
				ULS.SendTraceTag(2101282u, m_ULSCat, ULSTraceLevel.Monitorable, text);
				if (!flag2)
				{
					sPReliabilityMonitor.UnexpectedFailure(text);
					throw;
				}
			}
			catch (SmtpException ex5)
			{
				text = string.Format(CultureInfo.InvariantCulture, "Failed attempt {3} sending mail to recipients: {0}. Mail Subject: {1}. Error: SmtpException while sending email: {2}", msg.To.ToString(), msg.Subject, ex5.ToString(), i);
				ULS.SendTraceTag(2101283u, m_ULSCat, ULSTraceLevel.Monitorable, text);
				if (!flag2 && i >= num)
				{
					sPReliabilityMonitor.UnexpectedFailure(text);
					throw;
				}
			}
			catch (Exception ex6)
			{
				text = string.Format(CultureInfo.InvariantCulture, "Failed attempt {3} sending mail to recipients: {0}. Mail Subject: {1}. Error: Exception while sending email: {2}", msg.To.ToString(), msg.Subject, ex6.ToString(), i);
				ULS.SendTraceTag(2101312u, m_ULSCat, ULSTraceLevel.Monitorable, text);
				if (!flag2)
				{
					sPReliabilityMonitor.UnexpectedFailure(text);
					throw;
				}
			}
			if (!flag2 && !flag && i < num)
			{
				ULS.SendTraceTag(2230344u, m_ULSCat, ULSTraceLevel.High, "Sleeping before resending mail to recipients: {0}. Mail Subject: {1}.", msg.To.ToString(), msg.Subject);
				Thread.Sleep(5000);
			}
		}
		if (flag)
		{
			sPReliabilityMonitor.Success();
			ULS.SendTraceTag(5857313u, m_ULSCat, ULSTraceLevel.Monitorable, "SPSMTPClient.Send::success");
			return;
		}
		ULS.SendTraceTag(6140769u, m_ULSCat, ULSTraceLevel.Monitorable, text);
		sPReliabilityMonitor.UnexpectedFailure(text);
		throw new InvalidOperationException(text);
	}

	private void SendOnce(System.Net.Mail.MailMessage msg, bool useAlternateServer)
	{
		if (msg.From == null || string.IsNullOrEmpty(msg.From.Address))
		{
			msg.From = m_sender;
		}
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU30) && string.Equals(msg.From.Address, m_sender.Address, StringComparison.OrdinalIgnoreCase))
		{
			msg.DeliveryNotificationOptions = DeliveryNotificationOptions.Never;
		}
		if (msg.ReplyToList.Count == 0 && m_replyTo != null)
		{
			msg.ReplyToList.Add(m_replyTo);
		}
		msg.BodyEncoding = Encoding.GetEncoding(m_webApp.OutboundMailCodePage);
		msg.IsBodyHtml = true;
		SPMailMessageHelper.CreateHeaders(msg);
		string text = string.Empty;
		if (ULS.ShouldTrace(m_ULSCat, ULSTraceLevel.Verbose))
		{
			text = " Stack Trace: " + new StackTrace().ToString();
		}
		bool flag = false;
		MailAddress sender = null;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU25) && IsMailMessageEnvelopeSenderAddressCustomized(msg))
		{
			ULS.SendTraceTag(8733001u, m_ULSCat, ULSTraceLevel.Monitorable, "Detected an email that overrides the default envelope sender");
			if ((!useAlternateServer && m_overrideEnvelopeSender) || (useAlternateServer && m_overrideEnvelopeSenderAlt))
			{
				flag = true;
				sender = msg.Sender;
				msg.Sender = m_senderWebApp;
			}
			else
			{
				ULS.SendTraceTag(8942023u, m_ULSCat, ULSTraceLevel.Monitorable, "The envelope sender on the email object will not be changed.");
			}
		}
		try
		{
			ULS.SendTraceTag(2434967u, m_ULSCat, ULSTraceLevel.Medium, "Attempting to send mail to recipients: {0}. Mail Subject: {1}.{2}", msg.To.ToString(), msg.Subject, text);
			if (useAlternateServer)
			{
				ULS.SendTraceTag(8742980u, m_ULSCat, ULSTraceLevel.Monitorable, "Attempting to send email using alternate SMTP server.");
				m_clientAlt.Send(msg);
				ULS.SendTraceTag(8742981u, m_ULSCat, ULSTraceLevel.Monitorable, "Succeeded sending email using alternate SMTP server.");
			}
			else
			{
				m_client.Send(msg);
			}
		}
		finally
		{
			if (flag)
			{
				msg.Sender = sender;
			}
		}
		ULS.SendTraceTag(2434968u, m_ULSCat, ULSTraceLevel.Medium, "Succeeded in sending mail to recipients: {0}. Mail Subject: {1}.{2}", msg.To.ToString(), msg.Subject, text);
	}

	private static SmtpClient CreateAlternateSmtpClient(SPWebApplication webApp, ULSCat ulsCat)
	{
		Utilities.GetPropertyValueFromWebApplicationPropertyBag<string>(webApp, "AltSmtpServerName", out var propertyValue);
		if (string.IsNullOrEmpty(propertyValue))
		{
			ULS.SendTraceTag(8742982u, ulsCat, ULSTraceLevel.Monitorable, "The alternate SMTP server is not set, so a corresponding SMTP client instance will not be created.");
			return null;
		}
		SmtpClient smtpClient = new SmtpClient();
		if (SPMailMessageHelper.IsEAIEnabled())
		{
			smtpClient.DeliveryFormat = SmtpDeliveryFormat.International;
		}
		smtpClient.Host = propertyValue;
		smtpClient.UseDefaultCredentials = true;
		if (SPMailMessageHelper.IsOutboundMailPortAndEnableSslEnabled())
		{
			if (Utilities.GetPropertyValueFromWebApplicationPropertyBag<int>(webApp, "AltOutboundMailPort", out var propertyValue2) && propertyValue2 > 0 && propertyValue2 <= 65535)
			{
				smtpClient.Port = propertyValue2;
			}
			if (Utilities.GetPropertyValueFromWebApplicationPropertyBag<bool>(webApp, "AltOutboundMailEnableSsl", out var propertyValue3))
			{
				smtpClient.EnableSsl = propertyValue3;
			}
		}
		if (SPMailMessageHelper.IsOutboundMailClientCertificateEnabled())
		{
			Utilities.GetPropertyValueFromWebApplicationPropertyBag<string>(webApp, "AltOutboundMailCertificateThumbprint", out var propertyValue4);
			ConfigureClientCertificate(smtpClient, propertyValue4, ulsCat);
		}
		return smtpClient;
	}

	private static void ConfigureClientCertificate(SmtpClient client, string certificateThumbprint, ULSCat ulsCat)
	{
		if (!string.IsNullOrEmpty(certificateThumbprint))
		{
			if (!client.EnableSsl)
			{
				ULS.SendTraceTag(8742983u, ulsCat, ULSTraceLevel.Monitorable, "A client certificate thumbprint is specified in the SMTP settings, but SSL is disabled.  SSL must be enabled to use the client certificate.");
			}
			X509Certificate x509Certificate = Utilities.FindCertificateByThumbprint(StoreName.My, certificateThumbprint);
			if (x509Certificate != null)
			{
				client.ClientCertificates.Add(x509Certificate);
				return;
			}
			string output = string.Format(CultureInfo.InvariantCulture, "SPSmtpClient:: Unable to find a single certificate using thumbprint: {0}.  More than one certificate may have been found.", new object[1] { certificateThumbprint });
			ULS.SendTraceTag(8742984u, ulsCat, ULSTraceLevel.Monitorable, output);
		}
	}

	private bool CanUseAlternateSmtpClient(System.Net.Mail.MailMessage msg)
	{
		if (m_clientAlt != null)
		{
			if (!m_overrideEnvelopeSenderAlt)
			{
				return !IsMailMessageEnvelopeSenderAddressCustomized(msg);
			}
			return true;
		}
		return false;
	}

	private bool IsMailMessageEnvelopeSenderAddressCustomized(System.Net.Mail.MailMessage msg)
	{
		bool result = false;
		MailAddress mailAddress = ((msg.Sender != null) ? msg.Sender : msg.From);
		MailAddress mailAddress2 = ((m_senderWebApp != null) ? m_senderWebApp : m_sender);
		if (mailAddress != null && !string.Equals(mailAddress.Address, mailAddress2.Address, StringComparison.OrdinalIgnoreCase))
		{
			result = true;
		}
		return result;
	}
}
