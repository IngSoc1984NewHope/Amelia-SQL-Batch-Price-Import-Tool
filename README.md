# Amelia SQL 报价同步工具

基于 `B_Imp.py` 业务逻辑，将 Amelia `adh_amelia_extras` / `adh_amelia_services` 的 phpMyAdmin SQL 转储与报价 Excel 同步，并提供批量修正、隐藏/恢复与 14 天本地备份。

## 运行

```bash
pip install -r requirements.txt
python main.py
```

## 打包（PyInstaller）

```bash
pip install pyinstaller
pyinstaller AmeliaApp.spec
```

生成的可执行文件在 `dist/AmeliaSQLTool.exe`。

## 功能概览

1. **备份恢复**：从 `APP/backups/` 中选择最近 14 天的时间戳，导出对应 SQL。
2. **拖放/浏览上传**：需同时提供 `adh_amelia_extras.sql` 与 `adh_amelia_services.sql`。
3. **导入**：上传报价 Excel，按原 `B_Imp` 规则更新 price / 新增 service 与 extra；必要时弹窗输入 `categoryId`。
4. **修正**：树形勾选 service/extra，单选字段，精确值 / 变化值 / 百分比，可选压力价位（个位为 9）。
5. **隐藏/恢复**：批量设置 service 的 `show` 为 0 或 1。
6. **导出**：输出目录不得与输入 SQL 或 Excel 同路径；导出后自动写入 `backups/` 留档（保留 14 天）。

## Prompt

已有的代码完成了这样的工作：按照【表格名】修改同一文件夹下的adh_amelia_extras.xlsx与adh_amelia_services.xlsx中的数据。这一过程涉及跨表格关联，adh_amelia_services.xlsx中的一行数据在现实中下辖adh_amelia_extras.xlsx中的多行数据，其隶属关系由adh_amelia_extras.xlsx中的serviceId确定。adh_amelia_extras.xlsx中的每一行数据都有一个serviceId，对应adh_amelia_services.xlsx中id与该serviceId一致的行。具体流程如下：
1、读取adh_amelia_extras.xlsx表中任意一个name为Screen Protector的行，依照其serviceId在adh_amelia_services.xlsx中找到id和它一致的条目，记其categoryId为SPId。
2、对于【表格名】中非第一行与第一列的非0或空数值；
	2.1、若列表头不为Screen Protector或Screen Protector (Privacy or Premium)，则在adh_amelia_services.xlsx中寻找name为该数值在【表格名】的行表头且categoryId不为SPId的行；
		2.1.1、若有这样的行，依照其id（下称tem）在adh_amelia_extras.xlsx中寻找serviceId一致且name为该数值在【表格名】的列表头的行；
			2.1.1.1、若有这样的行，将其price改为该数值；
			2.1.1.2、若没有这样的行，则在adh_amelia_extras.xlsx中遍历所有serviceId为tem的position，记录其最大值。并记录adh_amelia_extras.xlsx表格中id的最大值。随后在adh_amelia_extras.xlsx中添加一个新行，其id为adh_amelia_extras.xlsx表格中id最大值+1，name为该数值在【表格名】的列表头，price为该数值本身，maxQuantity为10，serviceId为tem，position为position最大值+1，aggregatedPrice为0，其余字段留空。完成后更新表格。
		2.1.2、若没有这样的行，则请求额外输入，问题为“请确定【该数值在【表格名】的行表头】的【该数值在【表格名】的列表头】服务归属的categoryId”。输入应为纯数值，若非纯数值则报错。该输入还应必须是已存在的categoryId，若adh_amelia_services.xlsx的categoryId中没有此值，报错。随后统计adh_amelia_services.xlsx中id的最大值以及categoryId为输入的categoryId的行中position的最大值。然后在adh_amelia_services.xlsx中添加新行，其中id为adh_amelia_services.xlsx中id的最大值+1（并记其为tem），name为该数值在【表格名】的行表头，color为#1788FB，price为0，status为visible，categoryId为刚刚新输入的categoryId，minCapacity为1，maxCapacity为10，duration为3600，bringingAnyone为1，priority为least_expensive，position为adh_amelia_services.xlsx中categoryId为输入的categoryId的行中position的最大值+1，show为1，aggregatedPrice为1，settings为{"payments":{"paymentLinks":{"enabled":false,"changeBookingStatus":false,"redirectUrl":null}},"zoom":{"enabled":false},"lessonSpace":{"enabled":false},"activation":{"version":"7.4.3"},"general":{"minimumTimeRequirementPriorToCanceling":null,"minimumTimeRequirementPriorToRescheduling":null},"googleMeet":{"enabled":false}}，recurringCycle为disabled，recurringSub为future，recurringPayment为0，depositPayment为disabled，depositPerPerson为1，deposit为0，fullPayment为0，mandatoryExtra为0，customPricing为{"enabled":false,"durations":{}}，其余字段留空。完成后更新表格。随后继续修改adh_amelia_extras.xlsx，在adh_amelia_extras.xlsx中遍历所有serviceId为tem的position，记录其最大值。并记录adh_amelia_extras.xlsx表格中id的最大值。随后在adh_amelia_extras.xlsx中添加一个新行，其id为adh_amelia_extras.xlsx表格中id最大值+1，name为该数值在【表格名】的列表头，price为该数值本身，maxQuantity为10，serviceId为tem，position为position最大值+1，aggregatedPrice为0，其余字段留空。完成后更新表格。
	2.2、若列表头为Screen Protector或Screen Protector (Privacy or Premium)，则在adh_amelia_services.xlsx中寻找name为该数值在【表格名】的行表头且categoryId为SPId的行；
		2.2.1、若有这样的行，依照其id（下称tem）在adh_amelia_extras.xlsx中寻找serviceId一致且name为该数值在【表格名】的列表头的行；
			2.2.1.1、若有这样的行，将其price改为该数值；
			2.2.1.2、若没有这样的行，则在adh_amelia_extras.xlsx中遍历所有serviceId为tem的position，记录其最大值。并记录adh_amelia_extras.xlsx表格中id的最大值。随后在adh_amelia_extras.xlsx中添加一个新行，其id为adh_amelia_extras.xlsx表格中id最大值+1，name为该数值在【表格名】的列表头，price为该数值本身，maxQuantity为10，serviceId为tem，position为position最大值+1，aggregatedPrice为0，其余字段留空。完成后更新表格。
		2.2.2、若没有这样的行，则categoryId应为SPId。随后统计adh_amelia_services.xlsx中id的最大值以及categoryId为SPId的行中position的最大值。然后在adh_amelia_services.xlsx中添加新行，其中id为adh_amelia_services.xlsx中id的最大值+1（并记其为tem），name为该数值在【表格名】的行表头，color为#1788FB，price为0，status为visible，categoryId为SPId，minCapacity为1，maxCapacity为10，duration为3600，bringingAnyone为1，priority为least_expensive，position为adh_amelia_services.xlsx中categoryId为SPId的行中position的最大值+1，show为1，aggregatedPrice为1，settings为{"payments":{"paymentLinks":{"enabled":false,"changeBookingStatus":false,"redirectUrl":null}},"zoom":{"enabled":false},"lessonSpace":{"enabled":false},"activation":{"version":"7.4.3"},"general":{"minimumTimeRequirementPriorToCanceling":null,"minimumTimeRequirementPriorToRescheduling":null},"googleMeet":{"enabled":false}}，recurringCycle为disabled，recurringSub为future，recurringPayment为0，depositPayment为disabled，depositPerPerson为1，deposit为0，fullPayment为0，mandatoryExtra为0，customPricing为{"enabled":false,"durations":{}}，其余字段留空。完成后更新表格。随后继续修改adh_amelia_extras.xlsx，在adh_amelia_extras.xlsx中遍历所有serviceId为tem的position，记录其最大值。并记录adh_amelia_extras.xlsx表格中id的最大值。随后在adh_amelia_extras.xlsx中添加一个新行，其id为adh_amelia_extras.xlsx表格中id最大值+1，name为该数值在【表格名】的列表头，price为该数值本身，maxQuantity为10，serviceId为tem，position为position最大值+1，aggregatedPrice为0，其余字段留空。完成后更新表格。
输出为同一文件夹下的三个新文件，分别对应先前的adh_amelia_extras.xlsx与adh_amelia_services.xlsx以及一个txt格式的修改日志。

新需求是将其整合为一个小app。你可以使用PyInstaller和PySide6。在使用的开始，用户可以选择备份或向该程序拖拽上传两个sql文件，分别是adh_amelia_extras.sql和adh_amelia_services.sql。若上传不正确则报错。
1、若用户选择备份，则提供最近十四天输出adh_amelia_extras.sql和adh_amelia_services.sql的时间戳供用户选择，用户选择后输出对应时间戳时输出的adh_amelia_extras.sql和adh_amelia_services.sql；
2、若用户上传了文件，则允许用户选择导入或修改。
	2.1、若用户选择了导入，则要求用户上传一个Excel文件，该文件对应先前代码的【表格名】。随后要求用户选择输出地址。按先前代码一样修改adh_amelia_extras.sql和adh_amelia_services.sql并输出，其中“留空”及各字段格式应参考输入的adh_amelia_extras.sql和adh_amelia_services.sql。还要输出txt格式的修改日志。同时自己备份一份输出结果与txt日志留档。一共只留档最近十四天的内容。注意这一过程中有可能有询问额外信息的步骤。
	2.2、若用户选择了修改，则显示两个按钮——“修正”和“隐藏/恢复”。
		2.2.1、若用户选择了修正，则允许用户勾选修正的栏目。按照对应关系把adh_amelia_services.sql中的service和adh_amelia_extras.sql中的extra条目像两级菜单一样显示出来，并允许用户折叠菜单，还要提供全选选项。此处勾选父节点的意思是修改所有该节点下的extra。用户勾选了修正的条目后，程序从 CREATE TABLE 结构或 INSERT 列名中解析出adh_amelia_extras.sql表字段，并在 UI 中显示可修改字段让用户勾选需要更改的东西是什么。只允许单选。随后给用户三个选项，精确值、变化值或百分比并附带说明。精确值意为被勾选的栏目的对应值会被修改为用户输入的值，变化值意为被勾选的栏目的对应值会变化用户输入的值，百分比意为被勾选的栏目的对应值会变化用户输入的百分比。
			2.2.1.1、若用户选择精确值，要求用户输入该值。这里的输入值可能是字符串。将被勾选的栏目的对应值修改为用户输入的值。
			2.2.1.2、若用户选择变化值，要求用户输入该值。只接受小数点后不超过两位的值，可正可负。否则报错。此外用户还需要勾选一个栏目“是否自动改写为压力价位”。
				2.2.1.2.1、若用户勾选了自动改写为压力价位，则进一步扩展三个选择按钮，即向下取整、向上取整还是四舍五入取整。
					2.2.1.2.1.1、若用户选择了向下取整，将被勾选的栏目的对应值变化用户输入的值后向下取整到不超过当前值的、个位为 9 的最大整数。注意如果任意结果小于 0，应该报错。
					2.2.1.2.1.2、若用户选择了向上取整，将被勾选的栏目的对应值变化用户输入的值后向上取整到不低于当前值的、个位为 9 的最小整数。注意如果任意结果小于 0，应该报错。
					2.2.1.2.1.3、若用户选择了相邻取整，将被勾选的栏目的对应值变化用户输入的值后向最近的个位数字为9的整值取整。注意如果任意结果小于 0，应该报错。
				2.2.1.2.2、若用户没有勾选自动改写为压力价位，将被勾选的栏目的对应值变化用户输入的值。注意如果任意结果小于 0，应该报错。
			2.2.1.3、若用户选择百分比，要求用户输入该值。输入框后要预包含“%”。提示用户输入99意为增加99%，输入-10意为减少10%。只接受小数点后不超过两位的值，可正可负。否则报错。此外用户还需要勾选一个栏目“是否自动改写为压力价位”。
				2.2.1.3.1、若用户勾选了自动改写为压力价位，则进一步扩展三个选择按钮，即向下取整、向上取整还是四舍五入取整。
					2.2.1.3.1.1、若用户选择了向下取整，将被勾选的栏目的对应值变化用户输入的百分比后向下取整到不超过当前值的、个位为 9 的最大整数。注意如果任意结果小于 0，应该报错。
					2.2.1.3.1.2、若用户选择了向上取整，将被勾选的栏目的对应值变化用户输入的百分比后向上取整到不低于当前值的、个位为 9 的最小整数。注意如果任意结果小于 0，应该报错。
					2.2.1.3.1.3、若用户选择了相邻取整，将被勾选的栏目的对应值变化用户输入的百分比后向最近的个位数字为9的整值取整。注意如果任意结果小于 0，应该报错。
				2.2.1.3.2、若用户没有勾选自动改写为压力价位，将被勾选的栏目的对应值变化用户输入的百分比，向下保留到两位小数。注意如果任意结果小于 0，应该报错。
	2.3、若用户选择了隐藏/恢复，注明目前只支持对service的隐藏与恢复。显示adh_amelia_services.sql中的service，还要提供全选选项。再勾选框的下方是两个按钮，隐藏和恢复。
		2.3.1、若用户选择了隐藏，将被选中的条目的show改为0。
		2.3.2、若用户选择了恢复，将被选中的条目的show改为1。
3、要求用户选择输出地址。明确要求该地址不能与先前输入文件地址相同，否则报错。输出修改后的adh_amelia_extras.sql和adh_amelia_services.sql。