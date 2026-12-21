mytools
A non-commercial collection of Python utilities for internal training administration.
mytools helps with the repetitive spreadsheet work involved in running internal training sessions, including:
Assigning trainees to classes
Dividing trainees into groups
Generating course schedules and timetables
Splitting, merging, and reorganizing Excel workbooks and worksheets
Preparing related summary reports
The project is maintained by its original author and is shared as open source. It is not sold and is not used for commercial activity.
Requirements
Python 3
The Python packages listed in requirements.txt
Install the dependencies with:
pip install -r requirements.txt
Usage
The repository contains standalone scripts for individual administration tasks. Before running a script:
Read the script and check its input and output file paths.
Prepare a copy of your source spreadsheet.
Adjust the class, group, course, and timetable settings for your training session.
Run the script with Python and verify the generated files before using them.
Do not commit real trainee lists or other personal data to this repository. Use anonymized or sample data when reporting issues or sharing examples.
Contributing
Issues and pull requests are welcome. Please do not include real personal data in issues, examples, or test files.
License
This project is licensed under the MIT License. See LICENSE for details.

中文说明
mytools 是一组用于内部培训管理工作的 Python 工具，主要用于给学员分班、分组、生成课程安排和课表，并处理相关的 Excel 表格与汇总报表。
本项目为非商业开源项目，不对外销售，也不用于商业活动。
使用前请先查看对应脚本中的输入、输出路径，并使用源表格的副本进行测试。请勿将真实学员名单或其他个人信息提交到本仓库。
本项目采用 MIT 许可证，详见 LICENSE。
