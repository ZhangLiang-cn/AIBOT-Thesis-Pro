# 高校规则包字段规范

规则包必须保留：学校、学院、专业/学科、学位层次、学位类型、论文类型、培养/毕业批次、版本、生效日期、失效日期、官方来源 URL、来源文件哈希、核验时间、核验状态。

每条规则应包含 rule_id、scope、target、expected_value、severity、auto_fix、validation_method、source_excerpt、source_page、confidence 和 notes。

学校规范、学院细则与国家标准发生冲突时，展示冲突并让用户确认。
