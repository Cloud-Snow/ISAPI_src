<?xml version='1.0' encoding='iso-8859-1'?>
<xsl:stylesheet
    version="2.0"
    xmlns:a="http://schemas.microsoft.com/2003/10/Serialization/Arrays"
    xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
    xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
    xmlns:xsd="http://www.w3.org/2001/XMLSchema"
    xmlns:ed="http://schemas.datacontract.org/2004/07/Microsoft.Office.Server.Search.EmailDigest"
    xmlns:common="http://schemas.datacontract.org/2004/07/Microsoft.Office.Server.Search.EmailDigest.Common"
    xmlns:api="http://schemas.datacontract.org/2004/07/Microsoft.Office.Server.Search.DelveApi"
    xmlns:praise="http://schemas.datacontract.org/2004/07/Microsoft.Office.Server.Search.DelveApi.DataModel.Praise"
    xmlns:array="http://schemas.microsoft.com/2003/10/Serialization/Arrays"
    xmlns="http://www.w3.org/1999/xhtml">
    <xsl:output
        method="xhtml"
        doctype-system="http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd"
        doctype-public="-//W3C//DTD XHTML 1.0 Transitional//EN"
        indent="yes"/>

    <xsl:template match="/api:PraiseDataSourceOm.PraiseEmailContent">
        <html xmlns="http://www.w3.org/1999/xhtml">
            <head>
                <meta name="viewport" content="width=device-width"/>
                <meta http-equiv="Content-Type" content="text/html; charset=UTF-8"/>
                <title>
                    <xsl:value-of select="common:CommonStrings/array:KeyValueOfstringstring[array:Key='Subject']/array:Value" />
                </title>
            </head>
            <body bgcolor="#fffff" style="margin:0;padding:0;-webkit-font-smoothing:antialiased;-webkit-text-size-adjust:none;height:100%;width:100%;">
                <table style="margin:0;padding:0;width: 100%;">
                    <tr>
                        <td></td>
                        <td align="center" style="margin:2em auto 2em auto;padding:0;max-width:76em;-webkit-box-shadow:0 0 8px 4px rgba(213,213,213,.9);-moz-box-shadow:0 0 8px 4px rgba(213,213,213,.9);-ms-box-shadow:0 0 8px 4px rgba(213,213,213,.9);box-shadow:0 0 8px 4px rgba(213,213,213,.9);border:2px solid rgb(213,213,213);border-radius:5px;">
                            <div style="margin:2.2em 3em 3.2em 3em;padding:0;max-width:76em;">
                                <xsl:apply-templates select="api:Item" />
                            </div>
                        </td>
                        <td></td>
                    </tr>
                </table>
                <table style="margin:0;padding:0;width:100%;">
                    <tr>
                        <td style="width:100%;" align="center">
                            <div style="margin:1.3em auto;padding:0;max-width:76em;">
                                <p style="margin:0;padding:0;font-family:'Segoe UI',Tahoma,Verdana,Arial;font-size:1em;color:#9F9F9F;">
                                    <xsl:variable name="a">
                                        <xsl:call-template name="string-replace-all">
                                            <xsl:with-param name="text">
                                                <xsl:call-template name="string-replace-all">
                                                    <xsl:with-param name="text" select="common:CommonStrings/array:KeyValueOfstringstring[array:Key='Footer']/array:Value" />
                                                    <xsl:with-param name="replace" select="'{1}'" />
                                                    <xsl:with-param name="by" select="'&lt;/a>'" />
                                                </xsl:call-template>
                                            </xsl:with-param>
                                            <xsl:with-param name="replace" select="'{0}'" />
                                            <xsl:with-param
                                                name="by"
                                                select="concat('&lt;a href=&quot;', api:DelvePageUrl, '&quot; style=&quot;white-space:nowrap;color:#2BA6CB;&quot;>')" />
                                        </xsl:call-template>
                                    </xsl:variable>
                                    <xsl:value-of select="$a" disable-output-escaping="yes" />
                                </p>
                            </div>
                        </td>
                    </tr>
                </table>
            </body>
        </html>
    </xsl:template>

    <xsl:template match="api:Item">
        <p style="margin:0;padding:0;font-family:'Segoe UI',Tahoma,Verdana,Arial;font-size:1.25em;">
            <xsl:value-of select="praise:Message" />
        </p>
        <xsl:if test="not(praise:BadgeId[@xsi:nil='true'])">
            <xsl:variable name="subject" select="/common:CommonStrings/array:KeyValueOfstringstring[array:Key='Subject']/array:Value" />
            <p style="margin:3em 0 0 0;padding:0;">
                <img src="cid:badge" alt="{ $subject }" />
            </p>
            <h2 style="margin:.3em 0;padding:0;font-family:'Segoe UI',Tahoma,Verdana,Arial;font-weight:normal;font-size: 1.75em;color:#EC1B24;">
                <xsl:value-of select="$subject" />
            </h2>
        </xsl:if>
    </xsl:template>

    <xsl:template name="string-replace-all">
        <xsl:param name="text" />
        <xsl:param name="replace" />
        <xsl:param name="by" />
        <xsl:choose>
            <xsl:when test="contains($text, $replace)">
                <xsl:value-of select="substring-before($text,$replace)" />
                <xsl:value-of select="$by" />
                <xsl:call-template name="string-replace-all">
                    <xsl:with-param name="text" select="substring-after($text,$replace)" />
                    <xsl:with-param name="replace" select="$replace" />
                    <xsl:with-param name="by" select="$by" />
                </xsl:call-template>
            </xsl:when>
            <xsl:otherwise>
                <xsl:value-of select="$text" />
            </xsl:otherwise>
        </xsl:choose>
    </xsl:template>

</xsl:stylesheet>