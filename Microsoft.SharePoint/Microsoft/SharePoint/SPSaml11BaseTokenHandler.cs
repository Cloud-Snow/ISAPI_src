using System.IdentityModel.Tokens;
using System.Xml;
using Microsoft.IdentityModel.Claims;
using Microsoft.IdentityModel.Tokens;
using Microsoft.IdentityModel.Tokens.Saml11;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPSaml11BaseTokenHandler : Saml11SecurityTokenHandler
{
	internal SPSaml11BaseTokenHandler()
	{
	}

	internal SPSaml11BaseTokenHandler(XmlNodeList customConfigElements)
		: base(customConfigElements)
	{
	}

	protected override SamlAttributeStatement CreateAttributeStatement(SamlSubject samlSubject, IClaimsIdentity subject, Microsoft.IdentityModel.Tokens.SecurityTokenDescriptor tokenDescriptor)
	{
		using (new SPMonitoredScope("SPSaml11BaseTokenHandler.CreateAttributeStatement"))
		{
			subject.CompressGroupSid();
			return base.CreateAttributeStatement(samlSubject, subject, tokenDescriptor);
		}
	}

	protected override void ProcessAttributeStatement(SamlAttributeStatement samlStatement, IClaimsIdentity subject, string issuer)
	{
		using (new SPMonitoredScope("SPSaml11BaseTokenHandler.ProcessAttributeStatement"))
		{
			base.ProcessAttributeStatement(samlStatement, subject, issuer);
			subject.DecompressGroupSid();
		}
	}
}
