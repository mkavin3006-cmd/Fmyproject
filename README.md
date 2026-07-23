Network Port Scanner is a Python-based cybersecurity and networking tool designed to scan the TCP ports of a host that you own or are authorized to test. It identifies which ports are open by attempting TCP connections, helping users understand what network services are available on a system.

The application uses Python's socket programming to establish TCP connections and multithreading to scan multiple ports simultaneously, significantly reducing the overall scanning time. For open ports, the scanner can attempt banner grabbing, which retrieves information that some services voluntarily provide when a connection is established. This information can help identify the type of service or server software running on the port.

The scanner also generates a detailed report containing the target host, scanned port range, open ports, detected service information (when available), scan date and time, and the total duration of the scan. This report can be saved as a text file for later analysis or documentation.

This project is intended as a learning tool for networking and cybersecurity concepts. It demonstrates practical applications of socket programming, multithreading, file handling, and exception handling in Python while emphasizing that it should only be used on systems for which the user has explicit authorization to perform security testing.

Objectives
Develop a Python application to scan TCP ports on authorized systems.
Detect open ports efficiently using multithreading.
Perform basic banner grabbing to identify available services.
Generate and save a detailed scan report.
Strengthen understanding of networking, socket programming, and cybersecurity fundamentals.
Technologies Used
Programming Language: Python 3
Libraries: socket, concurrent.futures, datetime, os
Concepts: Socket Programming, TCP/IP Networking, Multithreading, File Handling, Exception Handling
Expected Outcome

The completed project provides a fast and efficient port scanning tool capable of identifying open TCP ports on authorized systems, retrieving basic service information when available, and generating a comprehensive report. It serves as a practical portfolio project for students interested in Python programming, networking, cybersecurity, and ethical hacking
