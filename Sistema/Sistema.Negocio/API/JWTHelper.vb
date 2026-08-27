Option Strict On
Option Explicit On
Imports System.IdentityModel.Tokens.Jwt
Imports System.Web.Script.Serialization
Imports Microsoft.IdentityModel.Tokens

Public Class JWTHelper

    Public Sub New()
	System.Diagnostics.Trace.WriteLine(">>> Entering New()")
    End Sub

    Public Shared Function GetZoomAuthorization() As String
		System.Diagnostics.Trace.WriteLine(">>> Entering GetZoomAuthorization()")
        Dim jss As New JavaScriptSerializer
        Dim tokenHandler As New JwtSecurityTokenHandler()
        Dim now As DateTime = DateTime.UtcNow
        Dim apiSecret As String = CustomXMLReader.GetRegistryValue("apiSecretJWT")
		System.Diagnostics.Trace.WriteLine(String.Format("GetZoomAuthorization(): apiSecret → {0}", apiSecret))
		System.Diagnostics.Trace.WriteLine(String.Format("GetZoomAuthorization(): symmetricKey → {0}", symmetricKey))
		System.Diagnostics.Trace.WriteLine(String.Format("GetZoomAuthorization(): tokenCode → {0}", tokenCode))
		System.Diagnostics.Trace.WriteLine(String.Format("GetZoomAuthorization(): tokenDescriptor → {0}", tokenDescriptor))
		System.Diagnostics.Trace.WriteLine(String.Format("GetZoomAuthorization(): tokenDescriptor.Issuer → {0}", tokenDescriptor.Issuer))
        Dim symmetricKey As Byte() = System.Text.Encoding.ASCII.GetBytes(apiSecret)
        Dim tokenCode As String = "1" 'CustomXMLReader.GetRegistryValue("tokenCode")
        Dim tokenDescriptor As SecurityTokenDescriptor = New SecurityTokenDescriptor()
        tokenDescriptor.Issuer = tokenCode
        tokenDescriptor.Expires = now.AddMinutes(30)
        tokenDescriptor.SigningCredentials = New SigningCredentials(New SymmetricSecurityKey(symmetricKey), SecurityAlgorithms.HmacSha256)
        Dim token As SecurityToken = tokenHandler.CreateToken(tokenDescriptor)
		System.Diagnostics.Trace.WriteLine(String.Format("GetZoomAuthorization(): token → {0}", token))
		System.Diagnostics.Trace.WriteLine(String.Format("GetZoomAuthorization(): tokenString → {0}", tokenString))
        Dim tokenString As String = tokenHandler.WriteToken(token)
		System.Diagnostics.Trace.WriteLine("<<< Exiting GetZoomAuthorization()")
        Return tokenString
    End Function
End Class
