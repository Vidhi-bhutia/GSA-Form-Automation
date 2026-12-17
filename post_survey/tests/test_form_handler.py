import unittest

from playwright.sync_api import sync_playwright

from config import MATRIX_LABEL, TOOLS
from form_handler import (
    _fill_field,
    _form_values,
    _label_pattern,
    _select_matrix,
    _select_or_type,
    _select_tools,
)


class FormHandlerLabelTests(unittest.TestCase):
    def test_slash_in_accessible_label_is_safe_for_playwright_selector(self):
        pattern = _label_pattern("College / University Name")
        self.assertIsNotNone(pattern.fullmatch("College / University Name"))
        self.assertNotIn("/", pattern.pattern)


class FormHandlerSelectionTests(unittest.TestCase):
    def setUp(self):
        self.playwright = sync_playwright().start()
        self.browser = self.playwright.chromium.launch(headless=True)
        self.page = self.browser.new_page()
        self.page.set_content(
            """
            <section role="group" aria-label="Branch / Major">
              <input id="branch" aria-label="Branch / Major" role="combobox"
                     aria-expanded="false" aria-haspopup="listbox">
              <div id="branch-list" role="listbox" hidden>
                <div role="option" aria-selected="false">Technology</div>
                <div role="option" aria-selected="false">Medical</div>
              </div>
            </section>
            <label id="tools-label" for="tools">Tools You Used Tonight</label>
            <div>
              <input id="tools" aria-labelledby="tools-label" role="combobox"
                     aria-expanded="false" aria-haspopup="listbox">
              <div id="tools-list" role="listbox" aria-multiselectable="true" hidden>
                <input placeholder="Find an option" aria-labelledby="tools-label" role="combobox">
                <div role="option" aria-selected="false">Gemini Chat</div>
                <div role="option" aria-selected="false">Lyria</div>
              </div>
            </div>
            <label for="ambassador-name">Ambassador Name</label>
            <input id="ambassador-name">
            <label for="ambassador-email">Ambassador's Gmail Address</label>
            <input id="ambassador-email">
            <label for="ambassador-gid">Ambassador's GID</label>
            <input id="ambassador-gid">
            <script>
              const branch = document.querySelector("#branch");
              const branchList = document.querySelector("#branch-list");
              const branchOptions = [...branchList.querySelectorAll('[role="option"]')];
              const showBranch = (query = "") => {
                branchList.hidden = false;
                branch.setAttribute("aria-expanded", "true");
                branchOptions.forEach(option => {
                  option.hidden = !option.textContent.toLowerCase().includes(query.toLowerCase());
                });
              };
              branch.addEventListener("click", () => showBranch());
              branch.addEventListener("input", () => showBranch(branch.value));
              branchOptions.forEach(option => option.addEventListener("click", () => {
                branch.value = option.textContent;
                branchOptions.forEach(item => item.setAttribute("aria-selected", "false"));
                option.setAttribute("aria-selected", "true");
                branch.setAttribute("aria-expanded", "false");
                branchList.hidden = true;
              }));

              const tools = document.querySelector("#tools");
              const toolsList = document.querySelector("#tools-list");
              const search = toolsList.querySelector('[placeholder="Find an option"]');
              const toolOptions = [...toolsList.querySelectorAll('[role="option"]')];
              const filterTools = () => toolOptions.forEach(option => {
                option.hidden = !option.textContent.toLowerCase().includes(search.value.toLowerCase());
              });
              tools.addEventListener("click", () => {
                toolsList.hidden = false;
                tools.setAttribute("aria-expanded", "true");
              });
              search.addEventListener("input", filterTools);
              toolOptions.forEach(option => option.addEventListener("click", () => {
                option.setAttribute(
                  "aria-selected",
                  option.getAttribute("aria-selected") === "true" ? "false" : "true"
                );
                search.value = "";
                filterTools();
              }));
              document.addEventListener("keydown", event => {
                if (event.key === "Escape") {
                  toolsList.hidden = true;
                  tools.setAttribute("aria-expanded", "false");
                }
              });
            </script>
            """
        )

    def tearDown(self):
        self.browser.close()
        self.playwright.stop()

    def test_single_select_opens_before_filtering_option(self):
        _select_or_type(self.page, "Branch / Major", "Technology")
        self.assertEqual(self.page.locator("#branch").input_value(), "Technology")

    def test_iteration_fields_use_live_labels_and_en_dash_values(self):
        labels = (
            "How many iterations it took before the Nano Banana vision board felt complete?",
            "How many iterations it took before the Lyria track felt complete?",
        )
        options = ("1\u20132", "3\u20135", "6\u201310", "10+")
        groups = "".join(
            f'<section role="group" aria-label="{label}">'
            f'<input id="iteration-{index}" aria-label="{label}" role="combobox" '
            'aria-expanded="false" aria-haspopup="listbox">'
            f'<div id="iteration-list-{index}" role="listbox" hidden>'
            + "".join(
                f'<div role="option" aria-selected="false">{option}</div>'
                for option in options
            )
            + "</div></section>"
            for index, label in enumerate(labels)
        )
        self.page.set_content(
            groups
            + """
            <script>
              document.querySelectorAll('[role="group"]').forEach(group => {
                const control = group.querySelector('[role="combobox"]');
                const list = group.querySelector('[role="listbox"]');
                const options = [...list.querySelectorAll('[role="option"]')];
                const show = query => {
                  list.hidden = false;
                  control.setAttribute("aria-expanded", "true");
                  options.forEach(option => {
                    option.hidden = !option.textContent.includes(query);
                  });
                };
                control.addEventListener("click", () => show(""));
                control.addEventListener("input", () => show(control.value));
                options.forEach(option => option.addEventListener("click", () => {
                  control.value = option.textContent;
                  control.setAttribute("aria-expanded", "false");
                  list.hidden = true;
                }));
              });
            </script>
            """
        )
        self.assertTrue(_fill_field(self.page, "nano_banana_iterations", "1\u20132"))
        self.assertTrue(_fill_field(self.page, "lyria_iterations", "3\u20135"))
        self.assertEqual(self.page.locator("#iteration-0").input_value(), "1\u20132")
        self.assertEqual(self.page.locator("#iteration-1").input_value(), "3\u20135")

    def test_multi_select_keeps_each_choice_and_is_idempotent(self):
        self.page.get_by_role("combobox", name="Tools You Used Tonight").first.click()
        _select_tools(
            self.page,
            "Tools You Used Tonight",
            "Gemini Chat|Lyria",
        )
        _select_tools(
            self.page,
            "Tools You Used Tonight",
            "Gemini Chat|Lyria",
        )
        selected = self.page.locator(
            '#tools-list [role="option"][aria-selected="true"]'
        ).all_text_contents()
        self.assertCountEqual(selected, ["Gemini Chat", "Lyria"])

    def test_common_ambassador_details_use_text_fields(self):
        values = {
            "ambassador_name": "  Alex Ambassador  ",
            "ambassador_email": " ambassador@example.com ",
            "ambassador_gid": "  12345  ",
        }
        for key, value in values.items():
            self.assertTrue(_fill_field(self.page, key, value))
        self.assertEqual(self.page.locator("#ambassador-name").input_value(), "Alex Ambassador")
        self.assertEqual(self.page.locator("#ambassador-email").input_value(), "ambassador@example.com")
        self.assertEqual(self.page.locator("#ambassador-gid").input_value(), "12345")

    def test_matrix_answers_are_retained_and_sent_to_the_matrix_handler(self):
        answers = {column: "Very positive" for column in TOOLS}
        answers["submission_authorized"] = "YES"
        values = _form_values(
            answers,
            {
                "ambassador_name": "Alex",
                "ambassador_email": "alex@example.com",
                "ambassador_gid": "12345",
            },
        )
        self.assertTrue(set(TOOLS).issubset(values))
        self.assertNotIn("submission_authorized", values)

        matrix_rows = "".join(
            f'<div role="group" aria-label="{tool}">'
            f'<input type="radio" aria-label="{tool}, Very positive">'
            "</div>"
            for tool in TOOLS.values()
        )
        self.page.set_content(f'<h3>{MATRIX_LABEL}</h3>{matrix_rows}')
        self.assertTrue(_select_matrix(self.page, values))
        for tool in TOOLS.values():
            self.assertTrue(
                self.page.get_by_role(
                    "radio",
                    name=f"{tool}, Very positive",
                    exact=True,
                ).is_checked()
            )


if __name__ == "__main__":
    unittest.main()
