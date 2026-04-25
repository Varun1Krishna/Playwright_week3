import { test, expect } from "@playwright/test";
import excel from "exceljs";

test("flipkart", async ({ page }) => {
  await page.goto("https://flipkart.com");
  await expect(page).toHaveURL(/flipkart/);

  await page.locator('//div[text()="Home"]').click();

  const grid = page
    .locator('//div[@class="grid-formation grid-column-2"]')
    .nth(0);
  await expect(grid).toBeVisible();
  await grid.click();

  const rating = page.locator('//div[@class="buvtMR"]').first();
  await expect(rating).toBeVisible();
  await rating.click();

  const filter = page.locator('//div[@class="WNv7PR"]').first();
  await expect(filter).toBeVisible();
  await filter.click();

  const [page2] = await Promise.all([
    page.waitForEvent("popup"),
    page.locator('//div[@class="RGLWAk"]').nth(4).click(),
  ]);

  await expect(page2).toHaveURL(/flipkart/);

  const titleLocator = page2.locator(
    '//h1[@class="v1zwn21l v1zwn26 _1psv1zeb9 _1psv1ze0"]',
  );
  const priceLocator = page2.locator(
    '//div[@class="v1zwn21l v1zwn20 _1psv1zeb9 _1psv1ze0"]',
  );

  await expect(titleLocator).toBeVisible();
  await expect(priceLocator).toBeVisible();

  const title = await titleLocator.innerText();
  const price = await priceLocator.innerText();

  console.log(title + " " + price);

  expect(title).not.toBe("");
  expect(price).not.toBe("");

  const addToCartBtn = page2.locator('//div[text()="Add to cart"]');
  await expect(addToCartBtn).toBeVisible();
  await addToCartBtn.click();

  let book = new excel.Workbook();
  await book.xlsx.readFile("C:/Users/HP/Desktop/sat ass/DDT/excel1.xlsx");

  let sheet = await book.getWorksheet("Sheet1");
  if (!sheet) {
    sheet = await book.addWorksheet("Sheet1");
  }

  sheet.getRow(1).getCell(1).value = title;
  sheet.getRow(1).getCell(2).value = price;

  await book.xlsx.writeFile("C:/Users/HP/Desktop/sat ass/DDT/excel1.xlsx");
  expect(sheet.getRow(1).getCell(1).value).toBe(title);
});
