import React, { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

// 获取香名称
function getDisplayName(item) {
  return (
    item["香气名称"] ||
    item["name_zh"] ||
    item["名称"] ||
    item["Name"] ||
    item["name"] ||
    "(未命名)"
  );
}

// 标签分割
function splitTags(raw) {
  if (!raw) return [];
  return String(raw)
    .split(/[、，,；;\s/]+/)
    .map((t) => t.trim())
    .filter(Boolean);
}

// 各分类专属颜色映射
const categoryColors = {
  "花香": ["#f6cec1", "#f6bab0", "#f0ada0", "#f19790", "#e99d96", "#e67762", "#e45237", "#f25a47", "#e94829", "#f04b22", "#e83828", "#e31b13", "#c83c23", "#d42517", "#d23918", "#c12c1f", "#b13b2e", "#b93a26", "#a64036", "#95302e", "#8f1d22", "#822327", "#7c1823", "#631218"],
  "青滋香": ["#D5EBE1", "#A4C9CC", "#108B96", "#B1D5C8", "#92C5C6", "#32788A", "#88BFB8", "#87C0CA", "#006D87", "#5DA39D", "#75C1C4", "#3D8E86", "#509296", "#6CA8AF", "#007175", "#41888A", "#5AA4AE", "#2B6868"],
  "草木香": ["#E8EDB9", "#ADD5A2", "#8DB799", "#A5D1B5", "#BFD1B2", "#A9BD70", "#8EAF8C", "#6BB392", "#B4BDA0", "#A0BF52", "#468C37", "#53976F", "#9DAA6C", "#84A740", "#49864D", "#1C8D6C", "#91AE84", "#6B8C32", "#357944", "#007D62", "#799A64", "#507936", "#3D6036", "#425539"],
  "木质香": ["#E9D1B5", "#BEA78B", "#804C2E", "#D2AE94", "#9E8368", "#68361A", "#BD9683", "#906C4A", "#50200A", "#9E725A", "#895D31", "#7C4622", "#955A42", "#845A33", "#5D3D21", "#81492C", "#82572D", "#533C1B"],
  "甜香": ["#fefbc4", "#f7eead", "#ece094", "#e1d078", "#d7c55f", "#b7a215"],
  "脂蜡香": ["#fff79a", "#ffee70", "#ecd354", "#d6bb46", "#c88703", "#d27301"],
  "膏香": ["#fdde5f", "#f0cb40", "#f4ca68", "#febd02", "#e69801", "#c5914a"],
  "琥珀香": ["#a99649", "#aa8534", "#bc863f", "#de8216", "#a95c14", "#ead89a", "#edc700", "#eab946", "#d3a335", "#dba163", "#e69801"],
  "动物香": ["#D4B59E", "#C8A27B", "#B98B55", "#A67241", "#8B5A2B", "#7A522D"],
  "辛香": ["#8ABCD1", "#66A9C9", "#4994C4", "#2775B6", "#2874AF", "#3271AE", "#11659A", "#106898", "#4182A4", "#4E7CA1", "#346C9C", "#A3BBDB", "#8BA3C7", "#88ABDA", "#6F94CD", "#5976BA", "#2E59A7"],
  "果香": ["#F0CFE3", "#EAB8D5", "#CE93BF", "#C08EAF", "#BC84A8", "#BA7AB1", "#AD6598", "#A35CBF", "#A6569D", "#8A1874", "#833C66", "#652A41"],
  "沉檀香": ["#FFFFF3", "#F5FBFE", "#ECEEFF", "#EBEEE8", "#F8F4ED", "#E4ECF0", "#EFF0F1", "#EBEEE1", "#FBECCD", "#DFE5E8", "#EBEEF0", "#E0E1D9", "#F2E6CE", "#D8E3E7", "#EAEBEB", "#E6E6DC", "#F9F1DB", "#C8D0D3", "#E2E1E4", "#EEEADC", "#E9DDB6", "#C2CCD0", "#D3D4D3", "#D5E0D5"]
};

// 获取分类对应的颜色
const getCategoryColor = (category, index) => {
  if (!category) return "#ffffff";
  const colorList = categoryColors[category] || categoryColors[Object.keys(categoryColors)[0]];
  return colorList[index % colorList.length];
};

// 获取分类对应的主色（用于按钮等）
const getCategoryPrimaryColor = (category) => {
  if (!category) return "#bfa36f";
  return categoryColors[category]?.[Math.floor(categoryColors[category].length / 2)] || "#bfa36f";
};

// 搜索框颜色
const searchColor = "#b1acb3";
const searchBtnColor = "#a08887";

export default function SpiceSearch() {
  const [data, setData] = useState([]);
  const [q, setQ] = useState("");
  const [suggestions, setSuggestions] = useState([]);
  const [page, setPage] = useState(1);
  const pageSize = 8;
  const [category, setCategory] = useState("");      // 一级分类
  const [subCategory, setSubCategory] = useState(""); // 二级分类
  const [showWelcome, setShowWelcome] = useState(true);
  const [popupItem, setPopupItem] = useState(null);   // 弹窗数据
  const [hoverCard, setHoverCard] = useState(null);   // 悬停卡片数据（控制右侧大卡片）

  // 用于点击外部关闭下拉建议
  const inputRef = useRef(null);
  const suggestRef = useRef(null);

  // 加载Excel数据
  useEffect(() => {
    fetch("/spice.xlsx")
      .then((res) => res.arrayBuffer())
      .then((ab) => {
        const wb = XLSX.read(ab, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        let json = XLSX.utils.sheet_to_json(ws);
        // 归并分类数据
        json = json.map(item => {
          if (item["香料类型"] === "单方香（沉香类）") {
            item["香料类型"] = "单方香";
          }
          if (item["香气名称"] === "柏子香") {
            item["气味类型"] = "木香";
          }
          if (item["香气名称"] === "鹧鸪斑") {
            item["气味类型"] = "沉檀香";
          }
          return item;
        });
        setData(json);
      });
  }, []);

  // 分组数据
  const grouped = React.useMemo(() => {
    const out = {};
    data.forEach(item => {
      let type = item["香料类型"] || "其他";
      if (!type) type = "其他";
      const aroma = item["气味类型"] || "其他";
      if (!out[type]) out[type] = {};
      if (!out[type][aroma]) out[type][aroma] = [];
      out[type][aroma].push(item);
    });
    return out;
  }, [data]);

  // 分类列表
  const mainCategories = React.useMemo(() => Object.keys(grouped), [grouped]);
  const subCategories = React.useMemo(
    () => (category && grouped[category] ? Object.keys(grouped[category]) : []),
    [grouped, category]
  );

  // 筛选数据
  const filteredData = React.useMemo(() => {
    let arr = [];
    if (q.trim()) {
      const lowerQ = q.trim().toLowerCase();
      arr = data.filter(item =>
        Object.values(item)
          .join(" ")
          .toLowerCase()
          .includes(lowerQ)
      );
    } else if (category && grouped[category]) {
      if (subCategory && grouped[category][subCategory]) {
        arr = grouped[category][subCategory];
      } else {
        arr = Object.values(grouped[category]).flat();
      }
    }
    return arr;
  }, [data, grouped, category, subCategory, q]);

  // 分页处理
  const total = filteredData.length;
  const totalPages = Math.ceil(total / pageSize);
  const pagedResults = filteredData.slice((page - 1) * pageSize, page * pageSize);

  // 搜索处理
  const handleSearch = () => {
    setPage(1);
    setSuggestions([]);
  };

  // 搜索联想
  const handleInputChange = (e) => {
    const val = e.target.value;
    setQ(val);
    if (val.trim()) {
      const lowerQ = val.trim().toLowerCase();
      setSuggestions(
        data
          .filter(item => {
            const name = getDisplayName(item).toLowerCase();
            const smellTag = (item["气味特征标签"] || "").toLowerCase();
            const sceneTag = (item["适用场景标签"] || "").toLowerCase();
            const cultureTag = (item["文化标签"] || "").toLowerCase();
            return name.includes(lowerQ) || smellTag.includes(lowerQ) || 
sceneTag.includes(lowerQ) || cultureTag.includes(lowerQ);
            })
      );
    } else {
      setSuggestions([]);
    }
  };

  // 选中搜索建议
  const handleSuggestionClick = (item) => {
    setQ(getDisplayName(item));
    setSuggestions([]);
    setPage(1);
    let type = item["香料类型"] || "其他";
    if (!type) type = "其他";
    const aroma = item["气味类型"] || "其他";
    setCategory(type);
    setSubCategory(aroma);
  };

  // 切换分类重置
  useEffect(() => {
    setSubCategory("");
    setPage(1);
  }, [category]);

  useEffect(() => {
    setPage(1);
  }, [subCategory]);

  // 点击外部关闭下拉建议
  useEffect(() => {
    function handleClickOutside(e) {
      if (
        suggestRef.current &&
        !suggestRef.current.contains(e.target) &&
        inputRef.current &&
        !inputRef.current.contains(e.target)
      ) {
        setSuggestions([]);
      }
    }
    if (suggestions.length > 0) {
      document.addEventListener("mousedown", handleClickOutside);
    }
    return () => {
      document.removeEventListener("mousedown", handleClickOutside);
    };
  }, [suggestions]);

  useEffect(() => {
  if (pagedResults.length > 0 && !hoverCard) {
    setHoverCard(pagedResults[0]);
  }
}, [pagedResults]);

  // 当前背景色
  const bgColor = category ? "#f7f3ea" : "#f7f3ea";

  // 欢迎页按钮色
  function getWelcomeBtnColor(idx) {
    const preset = [
      "#FFFFF3","#F5FBFE","#EBEEE8","#F8F4ED","#E4ECF0","#EFF0F1","#EBEEE1",
    ];
    return preset[idx % preset.length];
  }

  // 关闭弹窗
  function closePopup() {
    setPopupItem(null);
  }

  // 页面渲染
  return (
    <div style={{
      minHeight: "100vh",
backgroundImage: "url('/bottom-bg.png')", /* 底部背景图路径 */
    backgroundSize: "cover",
    backgroundPosition: "center bottom",      boxSizing: "border-box",
      overflow: "hidden",
      position:"relative"
    }}>


      {/* 欢迎页 */}
      {showWelcome && (
        <div style={{
          position: "fixed",
          zIndex: 9999,
          left: 0, top: 0, right: 0, bottom: 0,
          // 添加背景图
          backgroundImage: "url('/public/welcome-bg.jpg')",
          backgroundSize: "cover",
          backgroundPosition: "center",

          
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          flexDirection: "column",
          transition: "all 0.6s",
          animation: "fadeIn 0.8s"
        }}>
          <style>
            {`
            @keyframes fadeIn {
              from { opacity: 0; transform: scale(1.08);}
              to { opacity: 1; transform: scale(1);}
            }
            @keyframes popIn {
              0% { opacity: 0; transform: scale(0.7);}
              70% { opacity: 1; transform: scale(1.08);}
              100% { opacity: 1; transform: scale(1);}
            }
            `}
          </style>
          <div style={{
            fontSize: 55,
            fontWeight: 900,
            color: "#fff",
            fontWeight: 700,
            letterSpacing: 4,
            marginBottom: 24,
            textShadow: "0 4px 24px #fff",
            animation: "popIn 1s"
          }}>
            欢迎来到绘香集
          </div>
          <div style={{
            fontSize: 25,
            color: "#fff",
            fontWeight: 700,
            marginBottom: 36,
            opacity: 0.85,
            animation: "fadeIn 1.2s"
          }}>
            请选择你感兴趣的香类型
          </div>
          <div style={{
            display: "flex",
            gap: 18,
            flexWrap: "wrap",
            justifyContent: "center",
            animation: "fadeIn 2s"
          }}>
            {mainCategories.map((cat, idx) => (
              <button
                key={cat}
                onClick={() => {
                  setCategory(cat);
                  setShowWelcome(false);
                }}
                style={{
                  background: getWelcomeBtnColor(idx),
                  color: "#53565c",
                  fontWeight: 700,
                  fontSize: 25,
                  border: "none",
                  borderRadius: 16,
                  padding: "16px 32px",
                  margin: "8px 0",
                  boxShadow: "0 2px 12px #BFA36F22",
                  
                  
                }}
              >
                {cat}
              </button>
            ))}
          </div>
        </div>
      )}

      {/* 顶部搜索栏和分类选择器 */}
      <div
        style={{
          position: "fixed",
          top: 0,
          left: 0,
          right: 0,
          zIndex: 100,
          background: "#fff",
          boxShadow: "0 2px 8px rgba(0,0,0,0.08)",
          padding: "18px 0 12px 0",
          display: showWelcome ? "none" : "flex",
          flexDirection: "row",
          alignItems: "center",
          justifyContent: "center"
        }}
      >
        <div style={{ display: "flex", alignItems: "center", gap: 8, position: "relative" }}>
          <input
            ref={inputRef}
            value={q}
            onChange={handleInputChange}
            placeholder="输入关键词搜索"
            style={{
              padding: 8,
              fontSize: 16,
              width: 320,
              marginRight: 8,
              borderRadius: 8,
              border: `2px solid ${searchColor}`,
              color: searchColor,
              background: "#fff"
            }}
            onKeyDown={e => e.key === "Enter" && handleSearch()}
          />
          <button
            onClick={handleSearch}
            style={{
              padding: "8px 20px",
              fontSize: 16,
              borderRadius: 8,
              background: searchBtnColor,
              color: "#fff",
              border: "none",
              cursor: "pointer"
            }}
          >
            搜索
          </button>
          {/* 下拉建议 */}
          {suggestions.length > 0 && (
            <div
              ref={suggestRef}
              style={{
                background: "#fff",
                border: `1.5px solid ${searchColor}`,
                borderRadius: 8,
                marginTop: 4,
                boxShadow: "0 2px 8px rgba(0,0,0,0.08)",
                width: 320,
                maxHeight: 220,
                overflowY: "auto",
                position: "absolute",
                top: 44,
                left: 0,
                zIndex: 101
              }}
            >
              {suggestions.map((item, idx) => (
                <div
                  key={idx}
                  style={{
                    padding: "8px 12px",
                    cursor: "pointer",
                    borderBottom: idx === suggestions.length - 1 ? "none" : "1px solid #f0f0f0"
                  }}
                  onClick={() => handleSuggestionClick(item)}
                >
                  {getDisplayName(item)}
                </div>
              ))}
            </div>
          )}
        </div>
        {/* 分类选择器 */}
        <div style={{
          position: "absolute",
          right: 40,
          top: 18,
          display: "flex",
          gap: 12,
          minWidth: 120
        }}>
          {/* 一级分类 */}
          <select
            value={category}
            onChange={e => setCategory(e.target.value)}
            style={{
              padding: "8px 16px",
              fontSize: 16,
              borderRadius: 8,
              border: `1.5px solid ${getCategoryPrimaryColor(category)}`,
              background: "#fff",
              color: getCategoryPrimaryColor(category),
              fontWeight: 600,
              textAlign: "center",
              textAlignLast: "center"
            }}
          >
            <option value="">请选择类型</option>
            {mainCategories.map(cat => (
              <option key={cat} value={cat}>{cat}</option>
            ))}
          </select>
          {/* 二级分类 */}
          <select
            value={subCategory}
            onChange={e => setSubCategory(e.target.value)}
            style={{
              padding: "8px 16px",
              fontSize: 16,
              borderRadius: 8,
              border: `1.5px solid ${getCategoryPrimaryColor(category)}`,
              background: "#fff",
              color: getCategoryPrimaryColor(category),
              fontWeight: 600,
              textAlign: "center",
              textAlignLast: "center"
            }}
            disabled={!category}
          >
            <option value="">请选择气味</option>
            {subCategories.map(sub => (
              <option key={sub} value={sub}>{sub}</option>
            ))}
          </select>
        </div>
      </div>

      {/* 弹窗 */}
      {popupItem && (
        <div
          style={{
            position: "fixed",
            left: 0,
            top: 0,
            right: 0,
            bottom: 0,
            background: "rgba(0,0,0,0.25)",
            zIndex: 2000,
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            backdropFilter: "blur(4px)"
          }}
          onClick={closePopup}
        >
          <div
            style={{
              background: "#fff",
              borderRadius: 18,
              boxShadow: "0 8px 32px rgba(0,0,0,0.18)",
              minWidth: 320,
              maxWidth: "90vw",
              maxHeight: "80vh",
              overflowY: "auto",
              padding: "36px 32px 28px 32px",
              position: "relative",
              zIndex: 2001,
              animation: "popup-in 0.25s cubic-bezier(.4,2,.6,1)"
            }}
            onClick={e => e.stopPropagation()}
          >
            {/* 弹窗顶部颜色条 */}
            <div 
              style={{
                position: "absolute",
                top: 0,
                left: 0,
                right: 0,
                height: 6,
                borderRadius: "18px 18px 0 0",
                background: getCategoryPrimaryColor(popupItem["气味类型"] || popupItem["香料类型"])
              }}
            />

            {/* 标题 */}
            <div style={{ 
              fontSize: 26, 
              fontWeight: 700, 
              marginBottom: 24, 
              color: "#333",
              paddingTop: 8
            }}>
              {getDisplayName(popupItem)}
              {popupItem["香料类型"] && (
                <span style={{ 
                  color: getCategoryPrimaryColor(popupItem["气味类型"] || popupItem["香料类型"]), 
                  marginLeft: 8, 
                  fontSize: 15,
                  fontWeight: 500 
                }}>
                  ({popupItem["香料类型"]})
                </span>
              )}
            </div>
            
            {/* 详细信息 */}
            <div style={{ 
              display: "flex",
              flexDirection: "column",
              gap: 10,
              fontSize: 16,
              lineHeight: 1.6
            }}>
              <div><b>香料类型：</b>{popupItem["香料类型"] || "—"}</div>
              <div><b>气味类型：</b>{popupItem["气味类型"] || "—"}</div>
              <div><b>香气强度：</b>{popupItem["香气强度"] || "—"}</div>
              <div><b>嗅觉特征：</b>{popupItem["嗅觉特征"] || "—"}</div>
              <div><b>适用场景：</b>{popupItem["适用场景"] || "—"}</div>
              <div><b>香料来源：</b>{popupItem["香料来源"] || "—"}</div>
              <div><b>古典出处：</b>{popupItem["古典出处"] || "—"}</div>
              <div style={{ gridColumn: "1/-1" }}>
                <b>香气功效、应用：</b>{popupItem["香气功效、应用"] || "—"}
              </div>
            </div>
            
            {/* 关闭按钮 */}
            <div style={{ display: "flex", justifyContent: "center", marginTop: 32 }}>
              <button
                onClick={closePopup}
                style={{
                  padding: "10px 36px",
                  border: "none",
                  background: getCategoryPrimaryColor(popupItem["气味类型"] || popupItem["香料类型"]),
                  color: "#fff",
                  borderRadius: 8,
                  fontSize: 16,
                  cursor: "pointer",
                  boxShadow: "0 2px 8px rgba(0,0,0,0.1)",
                  transition: "background 0.2s"
                }}
                onMouseEnter={(e) => {
                  e.target.style.background = getCategoryPrimaryColor(popupItem["气味类型"] || popupItem["香料类型"]).replace(/[^,]+(?=\))/, '0.9');
                }}
                onMouseLeave={(e) => {
                  e.target.style.background = getCategoryPrimaryColor(popupItem["气味类型"] || popupItem["香料类型"]);
                }}
              >
                关闭
              </button>
            </div>
          </div>
        </div>
      )}

      {/* 主内容区：左侧小卡片 + 右侧大卡片 */}
      <div style={{
        paddingTop: 80,
        maxWidth: 1200,
        margin: "0 auto",
        paddingBottom: 120,
        backgroundImage: "url('/bottom-bg.jpg')", /* 底部背景图路径 */
        backgroundSize: "cover",
        backgroundPosition: "center bottom",        paddingLeft: 16,
        paddingRight: 16,
        display: "grid",
        gridTemplateColumns: "2fr 1fr",
        gap: 24
      }}>
        {/* 左侧小卡片区域 */}
        <div>
          {/* 统计信息 */}
          {!showWelcome && (
            <div style={{ 
              margin: "0 0 24px 0", 
              fontSize: 15, 
              color: "#666",
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center"
            }}>
              <div>共 {total} 条结果 {category && `- ${category}${subCategory ? ` > ${subCategory}` : ""}`}</div>
            </div>
          )}

          {/* 小卡片网格 */}
          <div style={{
            display: "grid",
            gridTemplateColumns: "repeat(auto-fill, minmax(250px, 1fr))",
            rowGap: 40,
            columnGap: 90
          }}>
            {pagedResults.length === 0 && !showWelcome ? (
              <div style={{
                gridColumn: "1/-1",
                height: 300,
                display: "flex",
                flexDirection: "column",
                alignItems: "center",
                justifyContent: "center",
                background: "#fff",
                borderRadius: 0,
                boxShadow: "0 2px 8px rgba(0,0,0,0.05)"
              }}>
                <div style={{ fontSize: 18, color: "#999", marginBottom: 8 }}>暂无匹配数据</div>
                <div style={{ fontSize: 14, color: "#bbb" }}>请尝试调整搜索关键词或分类</div>
              </div>
            ) : (
              pagedResults.map((item, idx) => {
                // 获取当前卡片的分类（优先使用气味类型）
                const currentCategory = item["气味类型"] || item["香料类型"];
                return (
                  <div
                    key={idx}
                    onMouseEnter={(e) => {
                      setHoverCard(item);
                      e.target.style.transform = "translateY(-4px)";
                      e.target.style.boxShadow = "0 8px 20px rgba(0,0,0,0.1)";
                    }}
                    onMouseLeave={(e) => {
                      e.target.style.transform = "translateY(0)";
                      e.target.style.boxShadow = "0 4px 12px rgba(0,0,0,0.06)";
                    }}
                    onClick={() => setPopupItem(item)}
                    style={{
                      minHeight: 200, 
                      maxHeight: 200,
                      minWidth: 320,
                      maxWidth: 320,
                      borderRadius: 0,
                      // 使用分类颜色
                      background: getCategoryColor(currentCategory, idx),
                      boxShadow: "0 4px 12px rgba(0,0,0,0.06)",
                      padding: "20px 20px",
                      cursor: "pointer",
                      transition: "transform 0.2s, boxShadow 0.2s"
                    }}
                  >
                    {/* 小卡片内容 */}
                    <div style={{ 
                      fontSize: 16, 
                      fontWeight: 700, 
                      marginBottom: 10, 
                      color: "#333"
                    }}>
                      {getDisplayName(item)}
                    </div>
                    
                    {/* 气味标签 */}
                    {splitTags(item["气味特征标签"]).length > 0 && (
                      <div style={{ marginBottom: 8 }}>
                        <div style={{ fontWeight: 700, marginBottom: 4 ,fontSize:12}}>气味特征标签：</div>
                        {splitTags(item["气味特征标签"]).map((t, tagIdx) => (
                          <span key={tagIdx} 
                            style={{ 
                              display: "inline-block", 
                              background: "#fff",
                              color: "#000",
                              border: "1px solid #eee",
                              padding: "2px 8px",
                              marginRight: 4,
                              marginBottom: 4,
                              fontSize: 12 
                            }}>
                            {t}
                          </span>
                        ))}
                      </div>
                    )}
                    
                    {/* 适用场景标签 */}
                    {splitTags(item["适用场景标签"]).length > 0 && (
                      <div style={{ marginBottom: 4 }}>
                        <div style={{ fontWeight: 700, marginBottom: 4 ,fontSize:12}}>适用场景标签：</div>
                        {splitTags(item["适用场景标签"]).map((t, tagIdx) => (
                          <span key={tagIdx}
                            style={{
                              display: "inline-block",
                              background: "#fff",
                              color: "#000",
                              borderRadius: 0,
                              padding: "2px 8px",
                              marginRight: 4,
                              marginBottom: 2,
                              fontSize: 12
                            }}>
                            {t}
                          </span>
                        ))}
                      </div>
                    )}
                    
                    {/* 文化标签 */}
                    {splitTags(item["文化标签"]).length > 0 && (
                      <div>
                        <div style={{ fontWeight: 700, marginBottom: 4 ,fontSize:12}}>文化标签：</div>
                        {splitTags(item["文化标签"]).map((t, tagIdx) => (
                          <span key={tagIdx}
                            style={{
                              display: "inline-block",
                              background: "#fff",
                              color: "#000",
                              borderRadius: 0,
                              padding: "2px 8px",
                              marginRight: 4,
                              marginBottom: 2,
                              fontSize: 12
                            }}>
                            {t}
                          </span>
                        ))}
                      </div>
                    )}
                  </div>
                );
              })
            )}
          </div>
        </div>

        {/* 右侧大卡片区域 */}
        <div style={{
          position:"fixed",
          top: 90,
          bottom:40,
          right: 100,
          minWidth: 400,
          maxWidth: 400,
          minHeight: 450,
          maxHeight: 450,
          borderRadius: 0,
          padding: 24,
          boxSizing: "border-box",
          zIndex: 10
        }}>
          {hoverCard ? (
            // 悬停时显示的大卡片
            <div style={{
              minWidth:400,
              maxWidth:400,
              minHeight: 600,
              maxHeight:600,
              borderRadius: 0, 
              background: "#fff",
              padding: 24,
              boxShadow: "0 4px 16px rgba(0,0,0,0.12)",
              boxSizing: "border-box",
              marginLeft:"auto"
            }}>
              {/* 大卡片标题 */}
              <h2 style={{ 
                margin: "0 0 20px 0", 
                fontSize: 24,
                color: "#333",
                borderBottom: "1px solid #f0f0f0",
                paddingBottom: 12
              }}>
                {getDisplayName(hoverCard)}
                <span style={{ 
                  marginLeft: 10,
                  fontSize: 14,
                  color: "#666",
                  fontWeight: 400
                }}>
                  {hoverCard["香料类型"]} · {hoverCard["气味类型"]}
                </span>
              </h2>
              
              {/* 大卡片内容 */}
              <div style={{ 
                display: "grid", 
                gridTemplateColumns: "1fr 1fr", 
                gap: 16,
                fontSize: 15,
                lineHeight: 1.6
              }}>
                <div>
                  <p><b style={{ color: "#666" }}>香气强度：</b>{hoverCard["香气强度"] || "—"}</p>
                  
                </div>
                <div>
                  
                </div>
              </div>
              
              {/* 详细描述 */}
              <div style={{ marginTop: 16 }}>
                <p><b style={{ color: "#666", fontSize: 16 }}>香料来源：</b></p>
                <p style={{ color: "#444", lineHeight: 1.7 }}>
                  {hoverCard["香料来源"] || "—"}
                </p>
              </div>


              <div style={{ marginTop: 16 }}>
                <p><b style={{ color: "#666", fontSize: 16 }}>嗅觉特征：</b></p>
                <p style={{ color: "#444", lineHeight: 1.7 }}>
                  {hoverCard["嗅觉特征"] || "—"}
                </p>
              </div>
              
              <div style={{ marginTop: 16 }}>
                <p><b style={{ color: "#666", fontSize: 16 }}>香气功效与应用：</b></p>
                <p style={{ color: "#444", lineHeight: 1.7 }}>
                  {hoverCard["香气功效、应用"] || "—"}
                </p>
              </div>
            </div>
          ) : (
            // 未悬停时的提示
            <div style={{
              width: "100%",
              height: 400,
              borderRadius: 8,
              background: "#f5f5f5",
              display: "flex",
              alignItems: "center",
              justifyContent: "center",
              color: "#999",
              fontSize: 16,
              boxShadow: "0 2px 8px rgba(0,0,0,0.05)"
            }}>
              鼠标悬停左侧卡片查看详细信息
            </div>
          )}
        </div>
      </div>

      {/* 分页器 */}
      {!showWelcome && totalPages > 1 && (
        <div style={{
            position: "fixed",
            right: 24,
            bottom: 24,
            zIndex: 200,
            background: "#fff",
            borderRadius: 8,
            boxShadow: "0 4px 12px rgba(0,0,0,0.1)",
            padding: "8px 16px",
            display: "flex",
            gap: 8,
            alignItems: "center",
            fontSize: 14
        }}>
          <button 
            onClick={() => setPage(p => Math.max(1, p - 1))} 
            disabled={page === 1}
            style={{
              padding: "6px 12px",
              borderRadius: 4,
              border: "none",
              background: page === 1 ? "#f5f5f5" : "#f0f0f0",
              color: page === 1 ? "#ccc" : "#666",
              cursor: page === 1 ? "not-allowed" : "pointer",
              transition: "all 0.2s"
            }}
            onMouseEnter={(e) => {
              if (page !== 1) e.target.style.background = "#e8e8e8";
            }}

            onMouseLeave={(e) => {
              if (page !== 1) e.target.style.background = "#f0f0f0";
            }}
          >
            上一页
          </button>
          
          {/* 页码显示 */}
          {Array.from({ length: totalPages }, (_, i) => i + 1)
            .filter(pn => {
              if (pn === 1 || pn === totalPages) return true;
              return Math.abs(pn - page) <= 2;
            })
            .map((pn, idx, arr) => (
              <>
                {idx > 0 && arr[idx] - arr[idx - 1] > 1 && (
                  <span style={{ color: "#999", margin: "0 4px" }}>...</span>
                )}
                <button
                  key={pn}
                  onClick={() => setPage(pn)}
                  style={{
                    width: 32,
                    height: 32,
                    borderRadius: 4,
                    border: "none",
                    background: page === pn ? getCategoryPrimaryColor(subCategory || category) : "#f0f0f0",
                    color: page === pn ? "#fff" : "#666",
                    fontWeight: page === pn ? "bold" : "normal",
                    cursor: "pointer",
                    transition: "all 0.2s"
                  }}
                  onMouseEnter={(e) => {
                    if (page !== pn) e.target.style.background = "#e8e8e8";
                  }}
                  onMouseLeave={(e) => {
                    if (page !== pn) e.target.style.background = "#f0f0f0";
                  }}
                >
                  {pn}
                </button>
              </>
            ))
          }
          
          <button 
            onClick={() => setPage(p => Math.min(totalPages, p + 1))} 
            disabled={page === totalPages}
            style={{
              padding: "6px 12px",
              borderRadius: 4,
              border: "none",
              background: page === totalPages ? "#f5f5f5" : "#f0f0f0",
              color: page === totalPages ? "#ccc" : "#666",
              cursor: page === totalPages ? "not-allowed" : "pointer",
              transition: "all 0.2s"
            }}
            onMouseEnter={(e) => {
              if (page !== totalPages) e.target.style.background = "#e8e8e8";
            }}
            onMouseLeave={(e) => {
              if (page !== totalPages) e.target.style.background = "#f0f0f0";
            }}
          >
            下一页
          </button>
          
          {/* 页码信息 */}
          <span style={{ 
            color: "#888", 
            marginLeft: 8, 
            paddingLeft: 8, 
            borderLeft: "1px solid #eee" 
          }}>
            第 {page} / {totalPages} 页
          </span>
        </div>
      )}
    </div>
  );
}
