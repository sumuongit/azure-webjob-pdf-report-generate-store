# Azure WebJob – PDF Report Generation and Storage

## Overview

This project demonstrates an Azure WebJob implementation developed to automate PDF report generation and storage.

The application retrieves product data from SQL Server, processes the information, generates formatted PDF reports using PDFsharp and HTML rendering, and stores the generated reports in Azure Blob Storage.

The original implementation was developed for a client and deployed as an Azure WebJob. This public repository contains a limited version of the implementation, with certain client-specific configurations and deployment details excluded.

## Architecture and Workflow

The following diagram illustrates the report-generation workflow, from retrieving product data to storing the generated PDF in Azure Blob Storage.

flowchart TD
    A["Azure WebJob<br/>Automated Execution"] 
    B["SQL Server<br/>Retrieve Product Data"]
    C["Data Processing<br/>Prepare Report Content"]
    D["HTML Renderer<br/>Render Report Layout"]
    E["PDFsharp<br/>Generate PDF Document"]
    F["Generated PDF Report"]
    G["Azure Blob Storage<br/>Store PDF Report"]

    A --> B
    B --> C
    C --> D
    D --> E
    E --> F
    F --> G

    classDef azure fill:#e8f2ff,stroke:#2878c8,color:#174675
    classDef process fill:#f1f3f5,stroke:#687786,color:#263442
    classDef output fill:#e7f5eb,stroke:#27834a,color:#175b32

    class A,G azure
    class B,C,D,E process
    class F output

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

The application requires SQL Server and Azure Blob Storage connection strings.

1. Copy `App.config.example` and rename the copy to `App.config`.
2. Update the `SqlConnectionString` with your SQL Server credentials and database details.
3. Update the `StorageConnectionString` with your Azure Storage account name and access key.
4. Save the configuration before building and running the application.

**Note:** `App.config` contains local configuration and credentials and is excluded from version control. Only `App.config.example`, containing placeholder values, is included in this repository. Never commit actual credentials or access keys.

## Deployment

The original application was deployed and executed as an Azure WebJob.

The public repository is a limited version intended to demonstrate the core application logic. Client-specific deployment configurations and certain implementation details are not included.

## License

Add a repository-level license only if you have the rights to license the project and its included components.
