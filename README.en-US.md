# Software Copyright Source Code Generator

This is a tool used to generate application documents for software copyright registration. It can automatically extract source code from a project and generate a Word document that meets the requirements.

## Features

- Graphical User Interface (GUI), simple and easy to use
- Support for specifying multiple file extensions
- Automatic source code extraction and formatting
- Automatic addition of headers (software name and version number)
- Automatic addition of footers (author information)
- Generates documents compliant with software copyright application requirements (50 lines per page)
- Progress bar to display processing status

## Installation and Usage

### Method 1: Run the executable file directly

1. Download `code_generator.exe` in the `dist` directory.
2. Double-click to run.

### Method 2: Run via Python

1. Ensure Python 3.6 or higher is installed.
2. Install dependency libraries:
   ```
   pip install -r requirements.txt
   ```
3. Run the program:
   ```
   python code_generator.py
   ```
   Or run the batch file:
   ```
   run.bat
   ```

## Instructions for Use

1. Fill in the software name, version number, and author name.
2. Select the project path (the folder containing the source code).
3. Enter the file extensions to be extracted, separated by English commas (e.g., java,xml,yml).
4. Click the "Generate" button to start processing.
5. Wait for processing to complete; the generated Word document will be saved in the program's running directory.

## Notes

- The generated document name format is: [Software Name] Source Code (First and Last 30 Pages).docx
- The document contains a maximum of 60 pages, with approximately 50 lines of code per page.
- Supports source code files with UTF-8 and GBK encoding.

## License

This project is licensed under the Apache License 2.0. For details, please refer to the [LICENSE](LICENSE) file.

```
Copyright 2024 Your Name or Organization

Licensed under the Apache License, Version 2.0 (the "License");
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

    http://www.apache.org/licenses/LICENSE-2.0

Unless required by applicable law or agreed to in writing, software
distributed under the License is distributed on an "AS IS" BASIS,
WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
See the License for the specific language governing permissions and
limitations under the License.
```
