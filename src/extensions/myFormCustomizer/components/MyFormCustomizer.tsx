import * as React from "react";
import {
  TextField,
  Dropdown,
  IDropdownOption,
  PrimaryButton,
  DefaultButton,
} from "@fluentui/react";

export interface IMyFormCustomizerProps {
  context: any; // SPFx context
  displayMode: any;
  onClose: () => void;
  onSubmit: (data: {
    Title: string;
    Color: string;
    ModelNo: string;
    ModelYear: string;
  }) => Promise<void>;
}

const MyFormCustomizer: React.FC<IMyFormCustomizerProps> = ({
  context,
  displayMode,
  onClose,
  onSubmit,
}) => {
  const [title, setTitle] = React.useState("");
  const [color, setColor] = React.useState("");
  const [modelNo, setModelNo] = React.useState("");
  const [modelYear, setModelYear] = React.useState("");

  const colorOptions: IDropdownOption[] = [
    { key: "Red", text: "Red" },
    { key: "Blue", text: "Blue" },
    { key: "Black", text: "Black" },
    { key: "White", text: "White" },
    { key: "Silver", text: "Silver" },
  ];

  const handleSave = async (): Promise<void> => {
    if (!title || title.trim() === "") {
      alert("Title cannot be empty");
      return;
    }

    try {
      await onSubmit({
        Title: title,
        Color: color,
        ModelNo: modelNo,
        ModelYear: modelYear,
      });

      // ✅ Clear fields after successful save
      setTitle("");
      setColor("");
      setModelNo("");
      setModelYear("");

      alert("Item saved successfully!");
    } catch (error) {
      console.error(error);
      alert("❌ Error saving item. Check console.");
    }
  };

  return (
    <div style={{ padding: 20, maxWidth: 500 }}>
      <h2>🚗 Car Details Form</h2>
      <TextField
        label="Car Name"
        value={title}
        onChange={(_, val) => setTitle(val || "")}
        required
      />
      <Dropdown
        label="Color"
        options={colorOptions}
        selectedKey={color}
        onChange={(_, option) => setColor(option?.key as string)}
      />
      <TextField
        label="Model No."
        value={modelNo}
        onChange={(_, val) => setModelNo(val || "")}
      />
      <TextField
        label="Model Year"
        value={modelYear}
        onChange={(_, val) => setModelYear(val || "")}
      />
      <div style={{ marginTop: 20 }}>
        <PrimaryButton text="Save" onClick={handleSave} />
        <DefaultButton
          text="Close"
          onClick={onClose}
          style={{ marginLeft: 10 }}
        />
      </div>
    </div>
  );
};

export default MyFormCustomizer;
