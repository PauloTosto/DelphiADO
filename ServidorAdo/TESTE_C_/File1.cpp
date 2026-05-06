//---------------------------------------------------------------------------

#include <vcl.h>
#pragma hdrstop

#include <tchar.h>
//---------------------------------------------------------------------------

#pragma argsused

#ifndef UNICODE
#define UNICODE
#endif

#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif

#include <windows.h>
#include <winsock2.h>
#include <ws2tcpip.h>
#include <stdio.h>
#include <stdlib.h>             // Needed for _wtoi

#pragma comment(lib, "Ws2_32.lib")

int __cdecl wmain(int argc, wchar_t ** argv)
{
	WSADATA wsaData;
	int iResult = 0;
	int iError = 0;

	SOCKET s = INVALID_SOCKET;
	SOCKADDR_IN saLocal;
	int iOptval = 0;

	int iFamily = AF_UNSPEC;
	int iType = 0;
	int iProtocol = 0;

	int iPort = 0;

	// Validate the parameters
	if (argc != 5) {
		wprintf(L"usage: %ws <addressfamily> <type> <protocol> <port>\n", argv[0]);
		wprintf(L"    opens a socket for the specified family, type, & protocol\n");
		wprintf(L"    sets the SO_EXCLUSIVEADDRUSE socket option on the socket\n");
		wprintf(L"    then tries to bind the port specified on the command-line\n");
		wprintf(L"%ws example usage\n", argv[0]);
		wprintf(L"   %ws 0 2 17 5150\n", argv[0]);
		wprintf(L"   where AF_UNSPEC=0 SOCK_DGRAM=2 IPPROTO_UDP=17  PORT=5150\n",
				argv[0]);
		wprintf(L"   %ws 2 1 17 5150\n", argv[0]);
		wprintf(L"   where AF_INET=2 SOCK_STREAM=1 IPPROTO_TCP=6  PORT=5150\n", argv[0]);
		wprintf(L"   See the documentation for the socket function for other values\n");
		return 1;
	}

	iFamily = _wtoi(argv[1]);
	iType = _wtoi(argv[2]);
	iProtocol = _wtoi(argv[3]);

	iPort = _wtoi(argv[4]);

	if (iFamily != AF_INET && iFamily != AF_INET6) {
		wprintf(L"Address family must be either AF_INET (2) or AF_INET6 (23)\n");
		return 1;
	}

	if (iPort <= 0 || iPort >= 65535) {
		wprintf(L"Port specified must be greater than 0 and less than 65535\n");
		return 1;
	}
	// Initialize Winsock
	iResult = WSAStartup(MAKEWORD(2, 2), &wsaData);
	if (iResult != 0) {
		wprintf(L"WSAStartup failed with error: %d\n", iResult);
		return 1;
	}
	// Create the socket
	s = socket(iFamily, iType, iProtocol);
	if (s == INVALID_SOCKET) {
		wprintf(L"socket failed with error: %ld\n", WSAGetLastError());
		WSACleanup();
		return 1;
	}
	// Set the exclusive address option
	iOptval = 1;
	iResult = setsockopt(s, SOL_SOCKET, SO_EXCLUSIVEADDRUSE,
						 (char *) &iOptval, sizeof (iOptval));
	if (iResult == SOCKET_ERROR) {
		wprintf(L"setsockopt for SO_EXCLUSIVEADDRUSE failed with error: %ld\n",
				WSAGetLastError());
	}

	saLocal.sin_family = (ADDRESS_FAMILY) iFamily;
	saLocal.sin_port = htons( (u_short) iPort);
	saLocal.sin_addr.s_addr = htonl(INADDR_ANY);

	// Bind the socket
	iResult = bind(s, (SOCKADDR *) & saLocal, sizeof (saLocal));
	if (iResult == SOCKET_ERROR) {

		// Most errors related to setting SO_EXCLUSIVEADDRUSE
		//    will occur at bind.
		iError = WSAGetLastError();
		if (iError == WSAEACCES)
			wprintf(L"bind failed with WSAEACCES (access denied)\n");
		else
			wprintf(L"bind failed with error: %ld\n", iError);

	} else {
		wprintf(L"bind on socket with SO_EXCLUSIVEADDRUSE succeeded to port: %ld\n",
				iPort);
	}

	// cleanup
	closesocket(s);
	WSACleanup();

	return 0;
}


