# VCB List Report Automation

## Overview

The **VCB List Report Automation** project is a Python-based solution developed to streamline the maintenance and generation of the VCB List Report used by the AutoZone Finance team.

The project aims to reduce manual processing, improve data consistency, and minimize repetitive tasks by integrating Oracle Database queries, vendor reconciliation, fiscal calendar calculations, and Excel report generation.

The long-term objective is to provide a reliable automation solution that can operate with minimal or no manual intervention.

## Project Status

**Status:** Active Development

The core automation functionality has been developed and tested locally. Additional improvements are being implemented to support deployment, portability, and automated execution.

The project is currently transitioning from a development environment toward a user-ready solution.

## Key Features

### 1. Oracle Database Integration
- Establishes a connection to Oracle Database using Python.
- Retrieves vendor information through SQL queries.
- Uses environment variables for connection configuration.
- Supports automated data extraction.

### 2. Vendor Reconciliation
- Uses APV as the primary vendor identifier.
- Compares existing vendor records against the latest Oracle data.
- Identifies new vendors.
- Updates vendor names using the latest available information.
- Applies established vendor exclusion rules.
- Maintains vendor records sorted by APV in ascending order.

### 3. Excel Report Generation
- Processes the existing VCB List.
- Updates vendor information.
- Generates the updated Excel report.
- Preserves the required report structure.

### 4. Audit Reporting
- Generates an audit workbook documenting the reconciliation process.
- Provides a summary of processing results.
- Records vendor additions, exclusions, and modifications.
- Uses English naming conventions throughout the audit report.

### 5. AutoZone Fiscal Calendar
- Implements fiscal calendar calculations using Python.
- Supports fiscal years FY2001 through FY2030.
- Accounts for fiscal years containing 52 or 53 weeks.
- Uses 13 fiscal periods.
- Assigns week 53 to fiscal period 13 when applicable.
- Reduces dependency on manually maintained fiscal calendar spreadsheets.

## Technology Stack

| Technology | Purpose |
|---|---|
| Python | Core automation and data processing |
| Oracle Database | Vendor data source |
| SQL | Data extraction |
| Excel | Report generation and output |
| Windows Batch | Script execution and environment setup |
| Power Automate Desktop | Planned workflow integration |
| Git | Version control |

## Project Structure

The repository currently contains multiple development versions representing the evolution of the automation.

These versions include improvements to vendor reconciliation, Oracle integration, fiscal calendar calculations, and report generation.

A consolidated production-ready structure is planned for a future release.

## Configuration

The application uses environment variables to manage database connection settings and other configuration values.

Sensitive information, including database credentials, must not be committed to the repository.

Before execution, the following prerequisites must be satisfied:

1. Python must be installed.
2. Required Python dependencies must be available.
3. Oracle Database connectivity must be configured.
4. Environment variables must contain the required connection settings.
5. The user must have appropriate permissions to access the required data sources and report directories.

## Execution

During development, the automation can be executed through the project's Python scripts or Windows batch files.

The intended initial deployment will allow an assigned user to execute the automation through a simplified launcher.

Future versions are expected to support scheduled execution without manual intervention.

## Development Roadmap

### Phase 1: Core Automation
- [x] Establish Oracle Database connectivity.
- [x] Implement vendor reconciliation using APV.
- [x] Implement vendor name updates.
- [x] Generate updated Excel reports.
- [x] Generate audit reports.
- [x] Implement fiscal calendar calculations.
- [x] Develop fiscal calendar validation tests.

### Phase 2: Deployment Preparation
- [ ] Consolidate development versions.
- [ ] Finalize configuration management.
- [ ] Improve error handling and execution logging.
- [ ] Validate execution on another user's computer.
- [ ] Prepare end-user documentation.

### Phase 3: Workflow Integration
- [ ] Evaluate Power Automate Desktop integration.
- [ ] Implement automated execution monitoring.
- [ ] Evaluate scheduled execution through Windows Task Scheduler.
- [ ] Validate compatibility with corporate security policies.
- [ ] Evaluate fully unattended execution.

## Deployment Strategy

The initial deployment will focus on providing a reliable, manually triggered automation that can be executed from the assigned user's workstation.

The solution is being designed to minimize machine-specific dependencies and facilitate deployment across authorized corporate workstations.

Future improvements may introduce Power Automate Desktop integration or scheduled execution, depending on available permissions and infrastructure.

## Security Considerations

- Database credentials must be stored outside the source code.
- Environment files containing sensitive information must be excluded from Git.
- Generated reports containing corporate data must be handled according to company policies.
- Database access must use authorized accounts.
- Automated execution must comply with corporate IT requirements.

## Future Improvements

Potential enhancements include:

- Fully unattended report generation.
- Automated execution scheduling.
- Improved monitoring and error notifications.
- Simplified installation and configuration.
- Centralized report storage.
- Additional validation and automated testing.

## Maintainer

**Joseph Daniel Ramirez Torres**  
Finance Automation Intern  
AutoZone

## Usage

This project is intended for internal automation and operational support within AutoZone.

The repository and its contents should be handled in accordance with applicable corporate security and data management policies.
