# 审批实例附件字段参考

## API: GET /open-apis/approval/v4/instances/detail

CLI 调用：`lark-cli approval instances get --params '{"instance_code":"..."}'`

## 附件出现位置

### 1. form（表单字段）

`form` 是 JSON 字符串，包含所有表单 widget。附件类型的 widget 结构：

```json
{
  "id": "widget_id",
  "custom_id": "field_custom_id",
  "name": "附件",
  "type": "attachment",
  "value": [
    {
      "url": "https://...",
      "title": "file.pdf",
      "file_size": 102400,
      "type": "attachment"
    }
  ]
}
```

其他类型 widget（textarea, number, date 等）的 value 是纯文本，只有 `type: "attachment"` 的 widget 的 value 是文件数组。

### 2. operation_records（审批动态）

每个审批操作记录（通过、拒绝、转交等）可附带文件：

```json
{
  "node_name": "财务审批",
  "node_id": "46e6d96c...",
  "type": "PASS",
  "files": [
    {
      "url": "https://p3-approval-sign.byteimg.com/lark-approval-attachment/...",
      "title": "发票.pdf",
      "file_size": 186823,
      "type": "attachment"
    }
  ],
  "user_id": "f3ta757q",
  "comment": "已确认",
  "create_time": "1564590532967"
}
```

**按节点名称过滤：** 用 `node_name` 字段匹配，如 "财务审批"、"部门经理审批"。

### 3. comments（评论）

```json
{
  "id": "1234",
  "user_id": "f7cb567e",
  "comment": "请补充材料",
  "create_time": "1564590532967",
  "files": [
    {
      "url": "https://...",
      "title": "补充说明.png",
      "file_size": 204800,
      "type": "image"
    }
  ]
}
```

## 附件 URL 特性

- 临时签名 URL，有过期时间（x-expires 参数）
- 需要在获取审批详情后尽快下载
- 可直接用 HTTP GET 下载，不需要额外认证头

## 响应中的其他关键字段

- `instance_code`: 审批实例唯一标识
- `serial_number`: 审批单编号（如 202102060002），用于文件夹命名
- `definition_name`: 审批定义名称
- `status`: PENDING / APPROVED / REJECTED / CANCELED / DELETED
