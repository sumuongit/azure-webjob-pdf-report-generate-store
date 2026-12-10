# Azure WebJob – PDF Report Generation and Storage

## Overview

This project demonstrates an Azure WebJob implementation developed to automate PDF report generation and storage.

The application retrieves product data from SQL Server, processes the information, generates formatted PDF reports using PDFsharp and HTML rendering, and stores the generated reports in Azure Blob Storage.

The original implementation was developed for a client and deployed as an Azure WebJob. This public repository contains a limited version of the implementation, with certain client-specific configurations and deployment details excluded.

## Features

- Automated PDF report generation.
- Product data retrieval from SQL Server.
- HTML-based report rendering.
- PDF generation using PDFsharp.
- Azure Blob Storage integration for report storage.

## Technologies

- C#
- .NET Framework 4.7.2
- SQL Server
- PDFsharp
- HtmlRenderer
- Azure Blob Storage
- Microsoft Azure WebJobs

## Application Workflow

1. Retrieve product information from SQL Server.
2. Process the retrieved data.
3. Generate HTML content for the report.
4. Convert the rendered content into a PDF document.
5. Store the generated PDF in the configured storage location.

## Setup

1. Clone the repository.
2. Open `ProductReportGenerator.sln` in Visual Studio.
3. Restore the required NuGet packages.
4. Configure the database connection using the provided configuration template.
5. Build the solution.

## Configuration

The original application uses database and Azure Storage configuration settings.

Replace the example values with your own configuration. Do not commit actual credentials, connection strings, storage keys or other sensitive information.

## Deployment

The original application was deployed and executed as an Azure WebJob.

The public repository is a limited version intended to demonstrate the core application logic. Client-specific deployment configurations and certain implementation details are not included.
