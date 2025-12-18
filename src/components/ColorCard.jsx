import React from "react";
import "../styles/ColorCard.css";

const ColorCard = ({
  colorName,
  hexCode,
  rgb,
  cmyk,
  extra,
  large,
  vertical,
  hovered,
  animated,
}) => {
  return (
    <div
      className={
        "color-card" +
        (large ? " large" : "") +
        (vertical ? " vertical" : "") +
        (hovered ? " hovered" : "") +
        (animated ? " animated" : "")
        
      }
      style={{
        backgroundColor: hexCode,
        transition: animated
          ? "background 0.5s cubic-bezier(.4,2,.6,1), box-shadow 0.2s, transform 0.2s"
          : undefined,
      }}
    >
      <div className="color-name">{colorName}</div>
      <div className="color-value">HEX: <span>{hexCode}</span></div>
      <div className="color-value">RGB: <span>{rgb}</span></div>
      <div className="color-value">CMYK: <span>{cmyk}</span></div>
    </div>
  );
};

export default ColorCard;