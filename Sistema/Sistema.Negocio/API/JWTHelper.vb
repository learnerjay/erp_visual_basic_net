Option Strict On
Option Explicit On
Imports System.IdentityModel.Tokens.Jwt
Imports System.Web.Script.Serialization
Imports Microsoft.IdentityModel.Tokens
Imports Microsoft.Extensions.Logging

Public Class JWTHelper
Private Shared ReadOnly _logger As Microsoft.Extensions.Logging.ILogger = Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance

    Public Sub New()
	_logger.LogDebug(">>> Entering New()")
    End Sub

    Public Shared Function GetZoomAuthorization() As String
		_logger.LogDebug(">>> Entering GetZoomAuthorization()")
        Dim jss As New JavaScriptSerializer
        Dim tokenHandler As New JwtSecurityTokenHandler()
        Dim now As DateTime = DateTime.UtcNow
        Dim apiSecret As String = CustomXMLReader.GetRegistryValue("apiSecretJWT")
		_logger.LogDebug("GetZoomAuthorization(): apiSecret → {ApiSecret}", apiSecret)
		_logger.LogDebug("GetZoomAuthorization(): symmetricKey → {SymmetricKey}", symmetricKey)
		_logger.LogDebug("GetZoomAuthorization(): tokenCode → {TokenCode}", tokenCode)
		_logger.LogDebug("GetZoomAuthorization(): tokenDescriptor → {TokenDescriptor}", tokenDescriptor)
		_logger.LogDebug("GetZoomAuthorization(): tokenDescriptor.Issuer → {Arg0}", tokenDescriptor.Issuer)
        Dim symmetricKey As Byte() = System.Text.Encoding.ASCII.GetBytes(apiSecret)
        Dim tokenCode As String = "1" 'CustomXMLReader.GetRegistryValue("tokenCode")
        Dim tokenDescriptor As SecurityTokenDescriptor = New SecurityTokenDescriptor()
        tokenDescriptor.Issuer = tokenCode
        tokenDescriptor.Expires = now.AddMinutes(30)
        tokenDescriptor.SigningCredentials = New SigningCredentials(New SymmetricSecurityKey(symmetricKey), SecurityAlgorithms.HmacSha256)
        Dim token As SecurityToken = tokenHandler.CreateToken(tokenDescriptor)
		_logger.LogWarning("GetZoomAuthorization(): token → {Token}", token)
		_logger.LogDebug("GetZoomAuthorization(): tokenString → {TokenString}", tokenString)
        Dim tokenString As String = tokenHandler.WriteToken(token)
		_logger.LogDebug("<<< Exiting GetZoomAuthorization()")
        Return tokenString
    End Function
End Class
