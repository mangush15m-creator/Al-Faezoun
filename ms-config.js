// Microsoft sign-in settings for the live Excel link. Not secret (it is a public client ID).
export const MS = {
  clientId: "d8414e95-31fc-4148-8c96-b4fd81781873",
  // main workbook (students, payments, old debts, school debts) — shared with the other accountant
  shareLink: "https://1drv.ms/x/c/126577c532658c44/IQCzM8iyRB9qQIda3WwZWyMIAa30NSZbP1VlhIIbYhgi2vc?e=fzFinj",
  // optional: a SEPARATE workbook only you can open, holding the salaries sheet. Leave "" to read salaries from the main file.
  salariesLink: "https://1drv.ms/x/c/126577c532658c44/IQAUkJMf3TrgRY-qj5MMNWrUAQh1qM9kDDGIHOqnSVIs3tQ?e=MSjUfF",
  scopes: ["Files.ReadWrite", "User.Read"],
  refreshMinutes: 5,
};
