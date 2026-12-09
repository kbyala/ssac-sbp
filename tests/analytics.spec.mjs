import {test,expect} from '@playwright/test';
test('analytics counts, combined filters, empty state and responsive charts',async({page})=>{
 const rows=[{id:'a',firstName:'หนึ่ง',province:'ยะลา',affiliation:'สพม.ยะลา',position:'ผู้อำนวยการ',gender:'ชาย',status:'อนุมัติ'},{id:'b',firstName:'สอง',province:'ปัตตานี',affiliation:'สพม.ปัตตานี',position:'รองผู้อำนวยการ',gender:'หญิง',status:'รอตรวจสอบ'},{id:'c',firstName:'สาม',province:'ยะลา',affiliation:'สพม.ยะลา',position:'ผู้อำนวยการ',gender:'',status:'อนุมัติ'}];
 await page.route('**/api/login',r=>r.fulfill({json:{token:'test'}}));
 await page.route('**/api/listMembers',r=>r.fulfill({json:rows}));
 await page.goto('/');await page.click('#navAdmin');await page.fill('#password','test');await page.click('#loginForm button');
 await expect(page.locator('#analyticsTotal')).toHaveText('3 คน');await expect(page.locator('[data-chart=province]')).toContainText('2 คน · 67%');
 await expect(page.locator('.gender-item')).toHaveCount(3);for(const item of await page.locator('.gender-item').all())await expect(item).toContainText('1 คน · 33%');
 for(const width of [1440,768,390,320]){await page.setViewportSize({width,height:1000});expect(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth)).toBe(true);await page.screenshot({path:`test-results/analytics-${width}.png`,fullPage:true});}
 await page.selectOption('#filterProvince','ยะลา');await expect(page.locator('#analyticsTotal')).toHaveText('2 คน');await expect(page.locator('[data-chart=position]')).toContainText('2 คน · 100%');
 await page.selectOption('#filterGender','หญิง');await expect(page.locator('#analyticsTotal')).toHaveText('0 คน');await expect(page.locator('#memberCharts')).not.toContainText('NaN');await expect(page.locator('[data-chart=position]')).toContainText('ไม่มีข้อมูล');
 await page.click('#clearFilters');await expect(page.locator('#analyticsTotal')).toHaveText('3 คน');
 await page.click('#logoutBtn');await expect(page.locator('#memberCharts')).toBeEmpty();
});
