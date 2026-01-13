# 调试组件更新指南

本文档详细说明如何更新调试组件以支持工具函数的新功能。

## 更新原则

1. **保持现有功能** - 不要删除或修改现有 UI 控件的行为
2. **渐进增强** - 新功能作为可选项添加
3. **清晰的 UI 反馈** - 新选项需要有明确的标签和说明

---

## 更新步骤

### 1. 分析需要添加的 UI 控件

根据新增的 Options 字段类型，选择合适的 UI 控件：

| 字段类型 | 推荐控件 | FluentUI 组件 |
|----------|----------|---------------|
| `boolean` | 开关 | `Switch` |
| `string` | 文本输入 | `Input` |
| `number` | 数字输入 | `Input type="number"` |
| `enum` | 下拉选择 | `Dropdown` / `Select` |
| `string[]` | 多选 | `Checkbox` 组 |

### 2. 添加状态变量

```typescript
// 在组件顶部添加新的状态
const [newOption, setNewOption] = useState(false);  // 布尔选项
const [newValue, setNewValue] = useState("");       // 字符串选项
const [newNumber, setNewNumber] = useState(0);      // 数字选项
```

### 3. 添加 UI 控件

在 `optionsContainer` 中添加新的选项行：

```tsx
{/* 新增选项 / New option */}
<div className={styles.optionRow}>
  <Label>新选项名称</Label>
  <Switch
    checked={newOption}
    onChange={(_e, data) => setNewOption(data.checked)}
  />
</div>
```

### 4. 更新执行函数

在 `handleExecute` 中传递新选项：

```typescript
const handleExecute = async () => {
  // ... 现有代码 ...
  
  const options: ToolNameOptions = {
    // 现有选项
    existingOption,
    // 新增选项
    newOption,
  };
  
  const data = await toolName(options);
  // ...
};
```

### 5. 更新结果展示（如需）

如果返回值有新字段，更新结果展示区域：

```tsx
{result && (
  <Card className={styles.resultCard}>
    <CardHeader header={<Label weight="semibold">执行结果</Label>} />
    <Divider />
    {/* 现有字段 */}
    <div>现有字段: {result.existingField}</div>
    {/* 新增字段 */}
    {result.newField !== undefined && (
      <div>新字段: {result.newField}</div>
    )}
  </Card>
)}
```

---

## 完整示例

假设我们要给 `insertText` 工具添加 `selectAfterInsert` 选项：

### 更新前

```tsx
const InsertTextDebug: React.FC = () => {
  const [text, setText] = useState("");
  const [location, setLocation] = useState<"Cursor" | "Start" | "End">("Cursor");
  
  const handleInsert = async () => {
    await insertText({ text, location });
  };
  
  return (
    <div>
      <Input value={text} onChange={(_, d) => setText(d.value)} />
      <Button onClick={handleInsert}>插入</Button>
    </div>
  );
};
```

### 更新后

```tsx
const InsertTextDebug: React.FC = () => {
  const [text, setText] = useState("");
  const [location, setLocation] = useState<"Cursor" | "Start" | "End">("Cursor");
  // 新增状态 / New state
  const [selectAfterInsert, setSelectAfterInsert] = useState(false);
  
  const handleInsert = async () => {
    await insertText({ 
      text, 
      location,
      selectAfterInsert,  // 传递新选项 / Pass new option
    });
  };
  
  return (
    <div>
      <Input value={text} onChange={(_, d) => setText(d.value)} />
      
      {/* 新增选项 UI / New option UI */}
      <div className={styles.optionRow}>
        <Label>插入后选中文本</Label>
        <Switch
          checked={selectAfterInsert}
          onChange={(_e, data) => setSelectAfterInsert(data.checked)}
        />
      </div>
      
      <Button onClick={handleInsert}>插入</Button>
    </div>
  );
};
```

---

## 常见问题

### Q: 新选项应该放在 UI 的什么位置？

A: 按照以下优先级排列：
1. **必需选项** 放在最上面
2. **常用选项** 放在中间
3. **高级选项** 放在最下面，可以考虑用折叠面板

### Q: 如何处理废弃的选项？

A: 
1. 在 UI 上添加 "已废弃" 标签
2. 默认隐藏，通过 "显示高级选项" 展开
3. 在下一个大版本中移除

### Q: 新选项需要验证怎么办？

A: 在 `handleExecute` 中添加验证逻辑：

```typescript
const handleExecute = async () => {
  // 验证新选项 / Validate new option
  if (newNumber < 0) {
    setError("数值不能为负数");
    return;
  }
  
  // ... 执行逻辑 ...
};
```
