const navItems = document.querySelectorAll(".nav-item");
const sections = document.querySelectorAll(".content-section");
const pageTitle = document.querySelector("#pageTitle");

const titles = {
  dashboard: "首页看板",
  sales: "销售管理",
  purchase: "采购管理",
  inventory: "库存管理",
  finance: "财务简版",
  settings: "系统设置",
};

navItems.forEach((item) => {
  item.addEventListener("click", () => {
    const target = item.dataset.section;

    navItems.forEach((nav) => nav.classList.remove("active"));
    sections.forEach((section) => section.classList.remove("active"));

    item.classList.add("active");
    document.getElementById(target).classList.add("active");
    pageTitle.textContent = titles[target];
  });
});
